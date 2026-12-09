/* Template Designer — browser UI.
 *
 * State model (also the saved design format and, with assets inlined, the build spec):
 *   doc = { app, version, name, slide:{width,height,preset}, output:{format,keepBuiltin,samples},
 *           defaults:{<defaultKey>:{<field>:value}}, layouts:[{id,name,showMaster,bg.*,elements:[...]}],
 *           base:{name,asset,info}|null, assets:{<id>:dataURL},
 *           backgrounds:{<id>:{name,kind,css,image,xml,frozen,assets,file,source}}, masterBackground:<id>|'' }
 * backgrounds is the library of saved backgrounds taken from imported files (see reader.py); a layout
 * uses one with bg.type 'library' and bg.library <id>.
 * Element = flat object keyed by schema field keys, plus id/kind.
 * Images are stored once in doc.assets and referenced as "asset:<id>".
 */
'use strict';

const APP_ID = 'pptx-template-designer';
const AUTOSAVE_KEY = 'pptx-template-designer.autosave';
const FILE_KEY = 'pptx-template-designer.file'; // the autosaved design's file name and whether it has unsaved changes
const PX_PER_IN_100 = 96; // zoom label: 100% = 96 px per inch

let SCHEMA = null;
const FIELD = {}; // key -> field
let doc = null;
const ui = {
  layoutIdx: 0,
  sel: [], // selected element ids (current layout)
  tab: 'format',
  zoom: 1, // multiplier of "fit"
  ppi: 60,
  grid: { show: false, snap: true, size: 0.125 },
  openGroups: { geometry: true, placeholder: true, shape: true, text: true, font: true, paragraph: true, fill: true, line: true, picture: true, arrows: true },
  defaultsKey: 'textbox',
  pendingInsert: null,
  clipboard: null,
};

// ------------------------------------------------------------------------------------------
// utilities
// ------------------------------------------------------------------------------------------
const $ = (sel, root = document) => root.querySelector(sel);
const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));
const uid = (p = 'e') => p + Math.random().toString(36).slice(2, 9);
const clone = (o) => JSON.parse(JSON.stringify(o));
const blank = (v) => v === '' || v === null || v === undefined;
const round = (v, n = 3) => Math.round(v * 10 ** n) / 10 ** n;
const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function h(tag, attrs = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v === false || v === null || v === undefined) continue;
    if (k === 'class') el.className = v;
    else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k === 'html') el.innerHTML = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of children.flat()) {
    if (c === null || c === undefined || c === false) continue;
    el.append(c instanceof Node ? c : document.createTextNode(String(c)));
  }
  return el;
}

let toastTimer = null;
function toast(msg, isError = false) {
  const t = $('#toast');
  t.textContent = msg;
  t.className = 'show' + (isError ? ' error' : '');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.className = ''), isError ? 6000 : 2600);
}

function debounce(fn, ms) {
  let t;
  return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); };
}

function readFileAsDataURL(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = () => rej(r.error);
    r.readAsDataURL(file);
  });
}

function imageSize(src) {
  return new Promise((res) => {
    const img = new Image();
    img.onload = () => res({ w: img.naturalWidth, h: img.naturalHeight });
    img.onerror = () => res({ w: 4, h: 3 });
    img.src = src;
  });
}

function download(blob, filename) {
  const a = h('a', { href: URL.createObjectURL(blob), download: filename });
  document.body.append(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}

function safeFileName(s) {
  return (s || 'template').replace(/[\\/:*?"<>|]+/g, '_').trim() || 'template';
}

// ------------------------------------------------------------------------------------------
// schema helpers
// ------------------------------------------------------------------------------------------
function options(f) {
  if (f.options === '@backgrounds') return backgroundOptions();
  return typeof f.options === 'string' ? SCHEMA[f.options] : f.options || [];
}

// -- saved backgrounds --
const BG_KIND_LABEL = { solid: 'solid', gradient: 'gradient', picture: 'picture', pattern: 'pattern', none: 'no fill' };
function backgroundLabel(b) {
  return `${b.name} · ${BG_KIND_LABEL[b.kind] || b.kind}${b.source ? ' · ' + b.source : ''}`;
}
function backgroundOptions() {
  return [['', '— choose —'], ...Object.entries(doc.backgrounds || {}).map(([id, b]) => [id, backgroundLabel(b)])];
}
function bgEntry(id) {
  if (!id) return null;
  return (doc.backgrounds && doc.backgrounds[id]) || (activeCtx && activeCtx.backgrounds && activeCtx.backgrounds[id]) || null;
}
function paintSaved(node, b) {
  const img = b.kind === 'picture' && b.image ? assetUrl(b.image) : '';
  if (img) { node.style.backgroundImage = `url("${img}")`; node.style.backgroundSize = '100% 100%'; return true; }
  if (b.css || b.color) { node.style.background = b.css || b.color; return true; }
  return false;
}
function mergeBackgrounds(info, fileName) {
  doc.backgrounds = doc.backgrounds || {};
  let added = 0;
  for (const [id, b] of Object.entries(info.backgrounds || {})) {
    for (const a of b.assets || []) if (info.assets && info.assets[a] && !doc.assets[a]) doc.assets[a] = info.assets[a];
    if (!doc.backgrounds[id]) { doc.backgrounds[id] = { ...b, source: fileName }; added++; }
  }
  return added;
}
function removeBackground(id) {
  const users = doc.layouts.filter((l) => l['bg.type'] === 'library' && l['bg.library'] === id);
  const onMaster = doc.masterBackground === id;
  if ((users.length || onMaster) && !confirm(`${users.length + (onMaster ? 1 : 0)} layout(s) or the slide master use this background. Remove it anyway? They'll go back to the master background.`)) return;
  for (const l of users) l['bg.type'] = 'master';
  if (onMaster) doc.masterBackground = '';
  delete doc.backgrounds[id];
  commit();
  renderAll();
}
function appliesTo(f, kind) {
  return f.kinds.includes('*') || f.kinds.includes(kind);
}
function fieldsFor(kind) {
  return SCHEMA.fields.filter((f) => appliesTo(f, kind));
}
function defaultKey(el) {
  return el.kind === 'placeholder' ? 'ph:' + (el['ph.type'] || 'body') : el.kind;
}
function schemaDefault(f, el) {
  const d = f.default;
  if (d === null || typeof d !== 'object') return d;
  for (const k of [defaultKey(el), el.kind, '*']) if (k in d) return d[k];
  return '';
}
function userDefault(dk, key) {
  const d = doc.defaults[dk];
  return d && key in d ? d[key] : undefined;
}
function effectiveDefault(f, el) {
  const u = f.noDefault ? undefined : userDefault(defaultKey(el), f.key);
  return u !== undefined ? clone(u) : clone(schemaDefault(f, el));
}
function phLabel(t) {
  const o = SCHEMA.placeholderTypes.find((p) => p[0] === t);
  return o ? o[1] : t;
}
function kindLabel(el) {
  if (el.kind === 'placeholder') return phLabel(el['ph.type']) + ' placeholder';
  if (el.kind === 'shape') {
    const o = SCHEMA.shapeTypes.find((s) => s[0] === el['shape.type']);
    return o ? o[1] : 'Shape';
  }
  if (el.kind === 'preserved') return el['raw.label'] || 'Kept from file';
  return SCHEMA.kinds[el.kind].label;
}
function defaultKeys() {
  return [
    ['textbox', 'Text box'], ['shape', 'Shape'], ['line', 'Line'], ['picture', 'Picture'],
    ...SCHEMA.placeholderTypes.map(([t, l]) => ['ph:' + t, l + ' placeholder']),
  ];
}

// ------------------------------------------------------------------------------------------
// document model
// ------------------------------------------------------------------------------------------
const layout = () => doc.layouts[ui.layoutIdx];
const elById = (id) => layout().elements.find((e) => e.id === id);
const selected = () => ui.sel.map(elById).filter(Boolean);
// While drawing, `activeCtx` points at the master the layout belongs to (from the base file),
// so previews use its real theme, text styles, background and master graphics.
let activeCtx = null;
const slideW = () => (activeCtx && activeCtx.w) || doc.slide.width;
const slideH = () => (activeCtx && activeCtx.h) || doc.slide.height;

function ctxFor(lay, info = doc.base && doc.base.info) {
  const masters = (info && info.masters) || [];
  const m = masters[(lay && lay.master) || 0] || masters[0] || null;
  return {
    theme: (m && m.theme) || (info && info.theme) || {},
    styles: (m && m.styles) || null,
    bg: (m && m.bg) || null,
    overlay: (m && m.overlay) || [],
    backgrounds: (info && info.backgrounds) || null,
    assets: (info && info.assets) || null,
  };
}
function curCtx() {
  return activeCtx || ctxFor(layout());
}

function theme() {
  const t = curCtx().theme || {};
  return {
    majorFont: t.majorFont || 'Calibri',
    minorFont: t.minorFont || 'Calibri',
    colors: Object.assign({ dk1: '#000000', lt1: '#FFFFFF', accent1: '#4F81BD', tx2: '#1F497D' }, t.colors || {}),
  };
}

function placementFor(kind, phType) {
  const W = slideW(), H = slideH();
  const m = 0.5;
  if (kind === 'placeholder') {
    switch (phType) {
      case 'title': return { x: m, y: 0.3, w: W - 2 * m, h: 1.25 };
      case 'ctrTitle': return { x: 0.75, y: H * 0.3, w: W - 1.5, h: 1.6 };
      case 'subTitle': return { x: 1.5, y: H * 0.3 + 1.75, w: W - 3, h: 1.2 };
      case 'body': case 'obj': return { x: m, y: 1.75, w: W - 2 * m, h: H - 2.75 };
      case 'pic': case 'tbl': case 'chart': return { x: m, y: 1.75, w: (W - 2 * m) / 2 - 0.1, h: H - 2.75 };
      case 'dt': return { x: m, y: H - 0.6, w: 2.5, h: 0.4 };
      case 'ftr': return { x: W / 2 - 2, y: H - 0.6, w: 4, h: 0.4 };
      case 'sldNum': return { x: W - m - 2.5, y: H - 0.6, w: 2.5, h: 0.4 };
    }
  }
  if (kind === 'textbox') return { x: W / 2 - 2, y: H / 2 - 0.375, w: 4, h: 0.75 };
  if (kind === 'shape') return { x: W / 2 - 1.25, y: H / 2 - 0.75, w: 2.5, h: 1.5 };
  if (kind === 'line') return { x: W / 2 - 1.5, y: H / 2, w: 3, h: 0 };
  return { x: W / 2 - 1.5, y: H / 2 - 1, w: 3, h: 2 };
}

function uniqueName(base, elements) {
  const names = new Set(elements.map((e) => e.name));
  let i = 1;
  while (names.has(`${base} ${i}`)) i++;
  return `${base} ${i}`;
}

function newElement(kind, props = {}, elements = layout() ? layout().elements : []) {
  const el = { id: uid(), kind, ...props };
  if (kind === 'placeholder' && !el['ph.type']) el['ph.type'] = 'body';
  const place = placementFor(kind, el['ph.type']);
  for (const f of fieldsFor(kind)) {
    if (f.key in el) continue;
    const ud = f.noDefault ? undefined : userDefault(defaultKey(el), f.key);
    if (ud !== undefined) el[f.key] = clone(ud);
    else if (f.key in place) el[f.key] = place[f.key];
    else el[f.key] = clone(schemaDefault(f, el));
  }
  for (const k of ['x', 'y', 'w', 'h']) if (k in props) el[k] = props[k];
  // keep user-default sizes inside the slide
  el.x = clamp(el.x, 0, Math.max(0, slideW() - el.w));
  el.y = clamp(el.y, 0, Math.max(0, slideH() - el.h));
  if (!el.name) {
    const base = kind === 'placeholder' ? phLabel(el['ph.type']) : kind === 'shape' ? kindLabel(el) : SCHEMA.kinds[kind].label;
    el.name = uniqueName(base, elements);
  }
  return el;
}

function newLayout(name, elementSpecs = []) {
  const lay = { id: uid('L'), elements: [] };
  for (const f of SCHEMA.layoutFields) lay[f.key] = clone(f.default);
  lay.name = name;
  for (const [kind, props] of elementSpecs) lay.elements.push(newElement(kind, props, lay.elements));
  return lay;
}

const FOOTERS = [['placeholder', { 'ph.type': 'dt' }], ['placeholder', { 'ph.type': 'ftr' }], ['placeholder', { 'ph.type': 'sldNum' }]];
const LAYOUT_PRESETS = {
  'Title Slide': () => [['placeholder', { 'ph.type': 'ctrTitle' }], ['placeholder', { 'ph.type': 'subTitle' }], ...FOOTERS],
  'Title and Content': () => [['placeholder', { 'ph.type': 'title' }], ['placeholder', { 'ph.type': 'obj' }], ...FOOTERS],
  'Two Content': () => {
    const W = slideW(), H = slideH(), cw = (W - 1.25) / 2;
    return [['placeholder', { 'ph.type': 'title' }],
      ['placeholder', { 'ph.type': 'obj', x: 0.5, y: 1.75, w: cw, h: H - 2.75 }],
      ['placeholder', { 'ph.type': 'obj', x: 0.75 + cw, y: 1.75, w: cw, h: H - 2.75 }], ...FOOTERS];
  },
  'Section Header': () => {
    const W = slideW(), H = slideH();
    return [['placeholder', { 'ph.type': 'title', x: 0.75, y: H * 0.35, w: W - 1.5, h: 1.4, 'frame.anchor': 'b', 'para.align': 'l' }],
      ['placeholder', { 'ph.type': 'body', x: 0.75, y: H * 0.35 + 1.5, w: W - 1.5, h: 1, 'bullet.type': 'none', 'font.size': 20 }], ...FOOTERS];
  },
  'Title Only': () => [['placeholder', { 'ph.type': 'title' }], ...FOOTERS],
  'Picture with Caption': () => {
    const W = slideW(), H = slideH();
    return [['placeholder', { 'ph.type': 'title', x: 0.5, y: 0.5, w: W * 0.33, h: 1.4, 'font.size': 28, 'frame.anchor': 'b', 'para.align': 'l' }],
      ['placeholder', { 'ph.type': 'body', x: 0.5, y: 2, w: W * 0.33, h: H - 3, 'bullet.type': 'none', 'font.size': 16 }],
      ['placeholder', { 'ph.type': 'pic', x: W * 0.33 + 0.9, y: 0.5, w: W - W * 0.33 - 1.4, h: H - 1.5 }], ...FOOTERS];
  },
  'Blank': () => [...FOOTERS],
};

function newDoc() {
  const d = {
    app: APP_ID, version: 1, name: 'My Template',
    slide: { preset: '16:9', width: 13.333, height: 7.5 },
    output: { format: 'pptx', keepBuiltin: false, samples: true },
    defaults: {}, layouts: [], base: null, assets: {}, backgrounds: {}, masterBackground: '',
  };
  doc = d;
  d.layouts.push(newLayout('Title Slide', LAYOUT_PRESETS['Title Slide']()));
  d.layouts.push(newLayout('Title and Content', LAYOUT_PRESETS['Title and Content']()));
  return d;
}

function addAsset(dataUrl) {
  for (const [id, v] of Object.entries(doc.assets)) if (v === dataUrl) return id;
  const id = uid('a');
  doc.assets[id] = dataUrl;
  return id;
}
function assetUrl(ref) {
  if (!ref) return '';
  if (ref.startsWith('asset:')) return doc.assets[ref.slice(6)] || (activeCtx && activeCtx.assets && activeCtx.assets[ref.slice(6)]) || '';
  return ref;
}
function referencedAssets() {
  const used = new Set();
  const add = (v) => { if (typeof v === 'string' && v.startsWith('asset:')) used.add(v.slice(6)); };
  for (const l of doc.layouts) {
    add(l['bg.image']);
    for (const e of l.elements) add(e['picture.src']);
  }
  for (const d of Object.values(doc.defaults)) add(d['picture.src']);
  for (const b of Object.values(doc.backgrounds || {})) for (const a of b.assets || []) used.add(a);
  if (doc.base) {
    used.add(doc.base.asset);
    for (const m of (doc.base.info && doc.base.info.masters) || []) {
      add(m.bg && m.bg['bg.image']);
      for (const e of m.overlay || []) add(e['picture.src']);
    }
  }
  return used;
}

// ------------------------------------------------------------------------------------------
// history & persistence
// ------------------------------------------------------------------------------------------
const hist = { stack: [], idx: -1 };
function snapshot() {
  const { assets, ...rest } = doc;
  return JSON.stringify({ doc: rest, layoutIdx: ui.layoutIdx });
}
function resetHistory() {
  hist.stack = [snapshot()];
  hist.idx = 0;
}
function commit() {
  const s = snapshot();
  if (hist.stack[hist.idx] === s) return;
  hist.stack.splice(hist.idx + 1);
  hist.stack.push(s);
  if (hist.stack.length > 150) hist.stack.shift();
  hist.idx = hist.stack.length - 1;
  autosave();
  updateToolbar();
  updateFileState();
}
function restore(s) {
  const { doc: d, layoutIdx } = JSON.parse(s);
  const assets = doc.assets;
  doc = { ...d, assets };
  ui.layoutIdx = clamp(layoutIdx, 0, doc.layouts.length - 1);
  ui.sel = ui.sel.filter((id) => elById(id));
  renderAll();
  autosave();
  updateFileState();
}
function undo() {
  if (hist.idx <= 0) return;
  hist.idx--;
  restore(hist.stack[hist.idx]);
}
function redo() {
  if (hist.idx >= hist.stack.length - 1) return;
  hist.idx++;
  restore(hist.stack[hist.idx]);
}

let autosaveWarned = false;
const autosave = debounce(() => {
  try {
    storeSession();
    $('#statusRight').textContent = 'Autosaved ' + new Date().toLocaleTimeString();
  } catch (e) {
    if (!autosaveWarned) {
      autosaveWarned = true;
      toast('Autosave skipped: the design is too large for browser storage. Use “Save design” to keep your work.', true);
    }
  }
}, 600);

// The design and its file state go into local storage together, so they always match
function storeSession() {
  localStorage.setItem(AUTOSAVE_KEY, JSON.stringify(exportDesign()));
  localStorage.setItem(FILE_KEY, JSON.stringify({ name: file.name, dirty: isDirty() }));
}

function exportDesign() {
  const used = referencedAssets();
  const assets = {};
  for (const id of used) if (doc.assets[id]) assets[id] = doc.assets[id];
  return { ...clone({ ...doc, assets: {} }), assets, app: APP_ID, version: 1 };
}

function loadDesign(d) {
  if (!d || d.app !== APP_ID || !Array.isArray(d.layouts)) throw new Error('Not a Template Designer design file.');
  doc = Object.assign(newDocShell(), d);
  doc.assets = d.assets || {};
  doc.defaults = d.defaults || {};
  doc.backgrounds = d.backgrounds || {};
  doc.masterBackground = d.masterBackground || '';
  for (const l of doc.layouts) {
    l.id = l.id || uid('L');
    for (const f of SCHEMA.layoutFields) if (!(f.key in l)) l[f.key] = clone(f.default);
    l.elements = (l.elements || []).map((e) => {
      const el = { id: e.id || uid(), ...e };
      for (const f of fieldsFor(el.kind)) if (!(f.key in el)) el[f.key] = clone(schemaDefault(f, el));
      return el;
    });
  }
  ui.layoutIdx = 0;
  ui.sel = [];
  resetHistory();
  renderAll();
  zoomFit();
}
function newDocShell() {
  return { app: APP_ID, version: 1, name: 'My Template', slide: { preset: '16:9', width: 13.333, height: 7.5 },
    output: { format: 'pptx', keepBuiltin: false, samples: true }, defaults: {}, layouts: [], base: null, assets: {},
    backgrounds: {}, masterBackground: '' };
}

// ------------------------------------------------------------------------------------------
// preview: effective (inherited) values
// ------------------------------------------------------------------------------------------
const STYLE_KEYS = new Set(['font.name', 'font.size', 'font.color', 'font.bold', 'font.italic', 'font.underline', 'font.strike',
  'font.caps', 'font.spacing', 'para.align', 'para.lineSpacing', 'para.spaceBefore', 'para.spaceAfter', 'bullet.type', 'bullet.char',
  'bullet.number', 'bullet.color', 'bullet.indent', 'frame.anchor', 'frame.wrap', 'frame.marginL', 'frame.marginR', 'frame.marginT',
  'frame.marginB', 'frame.vert']);

function inherited(el, key) {
  const th = theme();
  const dk = defaultKey(el);
  const isTitle = dk === 'ph:title' || dk === 'ph:ctrTitle';
  const isFoot = dk === 'ph:dt' || dk === 'ph:ftr' || dk === 'ph:sldNum';
  const isBody = dk === 'ph:body' || dk === 'ph:obj' || dk === 'ph:subTitle';
  const isMediaPh = dk === 'ph:pic' || dk === 'ph:tbl' || dk === 'ph:chart';
  const styles = curCtx().styles;
  if (styles && STYLE_KEYS.has(key) && !(el.kind === 'shape' && key === 'font.color')) {
    const t = el['ph.type'];
    const fam = el.kind !== 'placeholder' ? 'other' : isTitle ? 'title' : isBody || isMediaPh ? 'body' : styles[t] ? t : 'other';
    const v = styles[fam] && styles[fam][key];
    if (!blank(v)) return v;
  }
  switch (key) {
    case 'font.name': return isTitle ? th.majorFont : th.minorFont;
    case 'font.size': return isTitle ? 44 : isFoot ? 12 : isBody || isMediaPh ? 32 : 18;
    case 'font.color': return el.kind === 'shape' ? th.colors.lt1 : isFoot ? '#898989' : th.colors.dk1;
    case 'para.align':
      if (isTitle || el.kind === 'shape' || isMediaPh || dk === 'ph:ftr') return 'ctr';
      if (dk === 'ph:sldNum') return 'r';
      return 'l';
    case 'frame.anchor': return isTitle || isFoot || el.kind === 'shape' || isMediaPh ? 'ctr' : 't';
    case 'frame.wrap': return true;
    case 'frame.marginL': case 'frame.marginR': return 0.1;
    case 'frame.marginT': case 'frame.marginB': return 0.05;
    case 'para.lineSpacing': return 1;
    case 'bullet.type': return isBody ? 'char' : 'none';
    case 'bullet.char': return '•';
    case 'bullet.indent': return isBody ? 0.375 : 0;
    default: return '';
  }
}
function eff(el, key) {
  const v = el[key];
  return blank(v) ? inherited(el, key) : v;
}

// ------------------------------------------------------------------------------------------
// rendering of slide content
// ------------------------------------------------------------------------------------------
function cssFont(name) {
  return `"${String(name).replace(/"/g, '')}", "Calibri", "Carlito", "Helvetica Neue", Arial, sans-serif`;
}

function hexToRgba(hex, alpha) {
  const s = String(hex || '#000').replace('#', '');
  const n = parseInt(s.length === 3 ? s.split('').map((c) => c + c).join('') : s, 16);
  return `rgba(${(n >> 16) & 255},${(n >> 8) & 255},${n & 255},${alpha})`;
}
function shade(hex, f) {
  const s = String(hex).replace('#', '');
  const n = parseInt(s, 16);
  const c = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((v) => Math.round(v * f));
  return '#' + c.map((v) => v.toString(16).padStart(2, '0')).join('');
}

function fillStyle(el) {
  const t = el['fill.type'];
  if (t === 'solid') return hexToRgba(el['fill.color'] || '#ffffff', 1 - (Number(el['fill.transparency']) || 0) / 100);
  if (t === 'none') return 'none';
  if (t === 'source') return el['fill.color'] ? hexToRgba(el['fill.color'], 1) : 'rgba(128,128,128,.25)';
  return el.kind === 'shape' ? theme().colors.accent1 : 'none';
}
function lineStyle(el, ppi) {
  const t = el['line.type'];
  const ptPx = ppi / 72;
  if (t === 'solid') {
    const wpt = blank(el['line.width']) ? 0.75 : Number(el['line.width']);
    return { color: el['line.color'] || '#000', width: wpt * ptPx, dash: el['line.dash'] || 'solid' };
  }
  if (t === 'none') return null;
  if (t === 'source') return { color: el['line.color'] || '#888', width: (Number(el['line.width']) || 0.75) * ptPx, dash: el['line.dash'] || 'solid' };
  if (el.kind === 'shape') return { color: shade(theme().colors.accent1, 0.7), width: 1 * ptPx, dash: 'solid' };
  if (el.kind === 'line') return { color: theme().colors.accent1, width: 2 * ptPx, dash: 'solid' };
  return null;
}

function numberLabel(scheme, n) {
  const roman = (num) => {
    const map = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
    let s = '';
    for (const [v, r] of map) while (num >= v) { s += r; num -= v; }
    return s;
  };
  const alpha = (num) => String.fromCharCode(96 + (((num - 1) % 26) + 1));
  switch (scheme) {
    case 'arabicParenR': return n + ')';
    case 'alphaLcPeriod': return alpha(n) + '.';
    case 'alphaUcPeriod': return alpha(n).toUpperCase() + '.';
    case 'alphaLcParenR': return alpha(n) + ')';
    case 'romanUcPeriod': return roman(n) + '.';
    case 'romanLcPeriod': return roman(n).toLowerCase() + '.';
    default: return n + '.';
  }
}

function renderText(el, ppi, text, container) {
  const ptPx = ppi / 72;
  const box = h('div', { class: 'txt' });
  const mL = eff(el, 'frame.marginL') * ppi, mR = eff(el, 'frame.marginR') * ppi;
  const mT = eff(el, 'frame.marginT') * ppi, mB = eff(el, 'frame.marginB') * ppi;
  Object.assign(box.style, { left: mL + 'px', top: mT + 'px', right: mR + 'px', bottom: mB + 'px' });
  const anchor = eff(el, 'frame.anchor');
  box.style.justifyContent = anchor === 'b' ? 'flex-end' : anchor === 'ctr' ? 'center' : 'flex-start';
  const size = Number(eff(el, 'font.size')) * ptPx;
  const deco = [];
  if (el['font.underline'] === true) deco.push('underline');
  if (el['font.strike'] === true) deco.push('line-through');
  Object.assign(box.style, {
    fontFamily: cssFont(eff(el, 'font.name')),
    fontSize: size + 'px',
    color: eff(el, 'font.color'),
    fontWeight: el['font.bold'] === true ? '700' : '400',
    fontStyle: el['font.italic'] === true ? 'italic' : 'normal',
    textDecoration: deco.join(' ') || 'none',
    textTransform: el['font.caps'] === 'all' ? 'uppercase' : 'none',
    fontVariant: el['font.caps'] === 'small' ? 'small-caps' : 'normal',
    letterSpacing: blank(el['font.spacing']) ? 'normal' : Number(el['font.spacing']) * ptPx + 'px',
    textAlign: { l: 'left', ctr: 'center', r: 'right', just: 'justify' }[eff(el, 'para.align')] || 'left',
    whiteSpace: eff(el, 'frame.wrap') === false ? 'pre' : 'pre-wrap',
  });
  const vert = el['frame.vert'];
  if (vert === 'vert' || vert === 'vert270') {
    box.style.writingMode = 'vertical-rl';
    if (vert === 'vert270') box.style.transform = 'rotate(180deg)';
    box.style.alignItems = { t: 'flex-end', ctr: 'center', b: 'flex-start' }[anchor] || 'flex-end';
    box.style.justifyContent = 'flex-start';
  }
  const btype = eff(el, 'bullet.type');
  const bulletChar = eff(el, 'bullet.char') || '•';
  const indentPx = Number(eff(el, 'bullet.indent') || 0) * ppi;
  const before = blank(el['para.spaceBefore']) ? 0 : Number(el['para.spaceBefore']) * ptPx;
  const after = blank(el['para.spaceAfter']) ? 0 : Number(el['para.spaceAfter']) * ptPx;
  const lineSpacing = Number(eff(el, 'para.lineSpacing') || 1);
  const lines = String(text || '').split('\n');
  const LEVEL_SCALE = [1, 0.875, 0.75, 0.625, 0.625];
  // -- lay the paragraphs out with fonts at `scale` and line spacing cut by `cut`, as
  // -- PowerPoint's normAutofit fontScale / lnSpcReduction do --
  const layOut = (scale, cut) => {
    box.replaceChildren();
    box.style.fontSize = size * scale + 'px';
    box.style.lineHeight = String(1.2 * Math.max(lineSpacing - cut, 0.1));
    lines.forEach((raw, i) => {
      const line = raw.replace(/^\t+/, '');
      const level = Math.min(raw.length - line.length, 4);
      const p = h('p');
      p.style.marginTop = before * scale + 'px';
      p.style.marginBottom = after * scale + 'px';
      if (level) p.style.fontSize = size * scale * LEVEL_SCALE[level] + 'px';
      const hasBullet = (btype === 'char' || btype === 'number') && line.length > 0;
      const marL = indentPx + level * Math.max(indentPx, 0.375 * ppi);
      if (marL > 0 || hasBullet) {
        p.style.paddingLeft = marL + 'px';
        p.style.textIndent = -indentPx + 'px';
      }
      if (hasBullet) {
        const label = btype === 'char' ? bulletChar : numberLabel(el['bullet.number'], i + 1);
        const b = h('span', { class: 'bul' }, label);
        b.style.width = Math.max(indentPx, size * scale * 0.9) + 'px';
        b.style.textDecoration = 'none';
        if (!blank(el['bullet.color'])) b.style.color = el['bullet.color'];
        p.append(b);
      }
      p.append(document.createTextNode(line || '​'));
      box.append(p);
    });
  };
  layOut(1, 0);
  if (eff(el, 'frame.autofit') === 'shrink') {
    // -- measuring needs the box on the page; the caller attaches it before the next frame --
    requestAnimationFrame(() => shrinkToFit(box, layOut, vert === 'vert' || vert === 'vert270'));
  }
  container.append(box);
}

// -- "Shrink text on overflow" steps, largest first, as unideck's Deck(overflow="shrink") and the
// -- exported file use: font scale 97.5% down to 50%, line spacing cut 10% below 90%, 20% below 80% --
const SHRINK_STEPS = Array.from({ length: 20 }, (_, i) => {
  const s = 0.975 - i * 0.025;
  return [s, s > 0.9 ? 0 : s > 0.8 ? 0.1 : 0.2];
});
const FITS = 0.01; // -- text this much (a fraction of its box) too tall still counts as fitting

function shrinkToFit(box, layOut, vertical) {
  if (!box.isConnected) return;
  const justify = box.style.justifyContent;
  box.style.justifyContent = 'flex-start'; // -- so overflow all shows up past the end
  const over = () => (vertical ? box.scrollWidth > box.clientWidth * (1 + FITS)
    : box.scrollHeight > box.clientHeight * (1 + FITS));
  if (over()) {
    let lo = 0, hi = SHRINK_STEPS.length; // -- the largest step that fits
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      layOut(...SHRINK_STEPS[mid]);
      if (over()) lo = mid + 1; else hi = mid;
    }
    layOut(...SHRINK_STEPS[Math.min(lo, SHRINK_STEPS.length - 1)]);
  }
  box.style.justifyContent = justify;
}

function renderElement(el, ppi, interactive) {
  const d = h('div', { class: `el kind-${el.kind}${el['ui.locked'] ? ' locked' : ''}`, 'data-id': el.id });
  const x = el.x * ppi, y = el.y * ppi, w = Math.max(el.w, 0) * ppi, hh = Math.max(el.h, 0) * ppi;
  Object.assign(d.style, { left: x + 'px', top: y + 'px', width: w + 'px', height: hh + 'px' });
  if (el.rotation && el.kind !== 'line') d.style.transform = `rotate(${el.rotation}deg)`;
  const svgNS = 'http://www.w3.org/2000/svg';

  if (el.kind === 'preserved') {
    d.append(h('div', { class: 'kept', title: 'Kept exactly as in the original file' }, interactive ? el['raw.label'] || 'Kept from file' : ''));
    return d;
  }

  if (el.kind === 'line') {
    const ln = lineStyle(el, ppi) || { color: 'transparent', width: 1, dash: 'solid' };
    const x1 = el['line.flipH'] ? w : 0, x2 = el['line.flipH'] ? 0 : w;
    const y1 = el['line.flipV'] ? hh : 0, y2 = el['line.flipV'] ? 0 : hh;
    const mid = uid('m');
    const head = el['line.headEnd'], tail = el['line.tailEnd'];
    const defs = (head !== 'none' ? Shapes.markerDef(mid + 'h', head, ln.color) : '') + (tail !== 'none' ? Shapes.markerDef(mid + 't', tail, ln.color) : '');
    const svg = document.createElementNS(svgNS, 'svg');
    svg.setAttribute('class', 'geom');
    svg.setAttribute('width', Math.max(w, 1));
    svg.setAttribute('height', Math.max(hh, 1));
    svg.innerHTML = `<defs>${defs}</defs>` +
      `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${ln.color}" stroke-width="${ln.width}" ` +
      `stroke-dasharray="${Shapes.dashArray(ln.dash, ln.width)}" stroke-linecap="${ln.dash === 'sysDot' ? 'round' : 'butt'}" ` +
      `${head !== 'none' ? `marker-start="url(#${mid}h)"` : ''} ${tail !== 'none' ? `marker-end="url(#${mid}t)"` : ''}/>` +
      (interactive ? `<line class="hit" x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="transparent" stroke-width="12"/>` : '');
    d.append(svg);
    return d;
  }

  if (el.kind === 'picture') {
    const src = assetUrl(el['picture.src']);
    const crop = h('div', { class: 'crop' });
    if (src) {
      const l = (Number(el['crop.left']) || 0) / 100, r = (Number(el['crop.right']) || 0) / 100;
      const t = (Number(el['crop.top']) || 0) / 100, b = (Number(el['crop.bottom']) || 0) / 100;
      const iw = w / Math.max(0.01, 1 - l - r), ih = hh / Math.max(0.01, 1 - t - b);
      crop.append(h('img', { src, draggable: 'false', alt: el['picture.alt'] || '',
        style: { width: iw + 'px', height: ih + 'px', left: -l * iw + 'px', top: -t * ih + 'px' } }));
    } else {
      crop.append(h('div', { class: 'noimg' }, 'No image — choose one in Format ▸ Picture'));
    }
    d.append(crop);
    const ln = lineStyle(el, ppi);
    if (ln) d.append(borderBox(ln));
    return d;
  }

  // textbox / shape / placeholder
  const fill = fillStyle(el);
  const ln = lineStyle(el, ppi);
  if (el.kind === 'shape') {
    const geo = Shapes.shapePath(el['shape.type'], w, hh);
    const svg = document.createElementNS(svgNS, 'svg');
    svg.setAttribute('class', 'geom');
    svg.setAttribute('width', Math.max(w, 1));
    svg.setAttribute('height', Math.max(hh, 1));
    const shadow = el['effects.shadow'] === 'theme' ? ' style="filter: drop-shadow(2px 3px 2px rgba(0,0,0,.35))"' : '';
    svg.innerHTML = `<path d="${geo.d}" fill="${fill}" ${geo.evenodd ? 'fill-rule="evenodd"' : ''} ` +
      `stroke="${ln ? ln.color : 'none'}" stroke-width="${ln ? ln.width : 0}" stroke-dasharray="${ln ? Shapes.dashArray(ln.dash, ln.width) : ''}"${shadow}/>`;
    d.append(svg);
  } else {
    if (fill !== 'none') d.style.background = fill;
    if (ln) d.append(borderBox(ln));
  }

  if (el.kind === 'placeholder') {
    const t = el['ph.type'];
    if (!ln && interactive) d.append(h('div', { class: 'ph-outline' }));
    if (interactive) d.append(h('div', { class: 'ph-badge' }, phLabel(t)));
    if (t === 'pic' || t === 'tbl' || t === 'chart') {
      const icon = { pic: '🖼', tbl: '▦', chart: '📊' }[t];
      const ic = h('div', { class: 'ph-icon' }, icon);
      ic.style.fontSize = Math.min(w, hh) * 0.28 + 'px';
      ic.style.opacity = '0.35';
      d.append(ic);
    }
    renderText(el, ppi, el['ph.prompt'], d);
  } else {
    if (interactive && el.kind === 'textbox') d.append(h('div', { class: 'hover-outline' }));
    renderText(el, ppi, el['text.content'], d);
  }
  return d;
}

function borderBox(ln) {
  const b = h('div', { class: 'border' });
  const style = ln.dash === 'solid' ? 'solid' : ln.dash === 'sysDot' ? 'dotted' : 'dashed';
  b.style.border = `${Math.max(ln.width, 0.5)}px ${style} ${ln.color}`;
  b.style.inset = -ln.width / 2 + 'px';
  return b;
}

function paintBackground(bg, spec) {
  const t = spec && spec['bg.type'];
  const saved = (t === 'library' || t === 'source') && bgEntry(spec['bg.library']);
  if (saved && paintSaved(bg, saved)) return true;
  if (t === 'library') return false;
  if (t === 'solid' || (t === 'source' && spec['bg.color'])) bg.style.background = spec['bg.color'];
  else if (t === 'picture' && spec['bg.image']) bg.style.backgroundImage = `url("${assetUrl(spec['bg.image'])}")`;
  else return false;
  return true;
}
function renderBackground(lay) {
  const bg = h('div', { class: 'bg' });
  const masterBg = !curCtx().foreign && bgEntry(doc.masterBackground);
  if (!paintBackground(bg, lay) && !(lay['bg.type'] === 'master' && ((masterBg && paintSaved(bg, masterBg)) || paintBackground(bg, curCtx().bg)))) bg.style.background = '#ffffff';
  return bg;
}

function renderSlideInto(container, lay, ppi, interactive, info) {
  const prev = activeCtx;
  activeCtx = info ? { ...ctxFor(lay, info), w: info.width, h: info.height, foreign: true } : ctxFor(lay);
  try {
    container.innerHTML = '';
    container.style.width = slideW() * ppi + 'px';
    container.style.height = slideH() * ppi + 'px';
    container.append(renderBackground(lay));
    if (lay.showMaster !== false) {
      for (const el of activeCtx.overlay) {
        const d = renderElement(el, ppi, false);
        d.classList.add('master-el');
        container.append(d);
      }
    }
    for (const el of lay.elements) container.append(renderElement(el, ppi, interactive));
  } finally {
    activeCtx = prev;
  }
}

// ------------------------------------------------------------------------------------------
// stage (interactive canvas)
// ------------------------------------------------------------------------------------------
function fitPpi() {
  const wrap = $('#stageWrap');
  const cw = wrap.clientWidth - 90, ch = wrap.clientHeight - 90;
  return Math.max(10, Math.min(cw / slideW(), ch / slideH()));
}

function renderStage() {
  const slide = $('#slide');
  ui.ppi = fitPpi() * ui.zoom;
  slide.classList.add('interactive');
  renderSlideInto(slide, layout(), ui.ppi, true);
  if (ui.grid.show) {
    const g = h('div', { class: 'grid' });
    const s = ui.grid.size * ui.ppi;
    const major = s * (ui.grid.size >= 0.5 ? 2 : Math.round(1 / ui.grid.size));
    g.style.backgroundImage =
      `linear-gradient(to right, rgba(60,120,255,.28) 1px, transparent 1px), linear-gradient(to bottom, rgba(60,120,255,.28) 1px, transparent 1px),` +
      `linear-gradient(to right, rgba(60,120,255,.10) 1px, transparent 1px), linear-gradient(to bottom, rgba(60,120,255,.10) 1px, transparent 1px)`;
    g.style.backgroundSize = `${major}px ${major}px, ${major}px ${major}px, ${s}px ${s}px, ${s}px ${s}px`;
    slide.append(g);
  }
  slide.append(h('div', { class: 'sel-layer', id: 'selLayer' }));
  renderSelection();
  $('#zoomLabel').textContent = Math.round((ui.ppi / PX_PER_IN_100) * 100) + '%';
}

function renderSelection() {
  const layer = $('#selLayer');
  if (!layer) return;
  layer.innerHTML = '';
  const sel = selected();
  const ppi = ui.ppi;
  for (const el of sel) {
    if (el.kind === 'line') {
      const [p1, p2] = lineEnds(el);
      if (sel.length === 1 && !el['ui.locked']) {
        layer.append(h('div', { class: 'handle end', 'data-handle': 'p1', style: { left: p1.x * ppi + 'px', top: p1.y * ppi + 'px', cursor: 'crosshair' } }));
        layer.append(h('div', { class: 'handle end', 'data-handle': 'p2', style: { left: p2.x * ppi + 'px', top: p2.y * ppi + 'px', cursor: 'crosshair' } }));
      } else {
        layer.append(h('div', { class: 'sel-box', style: { left: el.x * ppi - 2 + 'px', top: el.y * ppi - 2 + 'px', width: el.w * ppi + 4 + 'px', height: el.h * ppi + 4 + 'px' } }));
      }
      continue;
    }
    const box = h('div', { class: 'sel-box' + (el['ui.locked'] ? ' locked' : ''),
      style: { left: el.x * ppi + 'px', top: el.y * ppi + 'px', width: el.w * ppi + 'px', height: el.h * ppi + 'px',
        transform: el.rotation ? `rotate(${el.rotation}deg)` : '' } });
    if (sel.length === 1 && !el['ui.locked']) {
      const pos = { nw: [0, 0], n: [50, 0], ne: [100, 0], e: [100, 50], se: [100, 100], s: [50, 100], sw: [0, 100], w: [0, 50] };
      for (const [dir, [px, py]] of Object.entries(pos)) {
        box.append(h('div', { class: 'handle', 'data-handle': dir, style: { left: px + '%', top: py + '%', cursor: dir + '-resize' } }));
      }
    }
    layer.append(box);
  }
}

function lineEnds(el) {
  const x1 = el['line.flipH'] ? el.x + el.w : el.x, x2 = el['line.flipH'] ? el.x : el.x + el.w;
  const y1 = el['line.flipV'] ? el.y + el.h : el.y, y2 = el['line.flipV'] ? el.y : el.y + el.h;
  return [{ x: x1, y: y1 }, { x: x2, y: y2 }];
}
function setLineEnds(el, p1, p2) {
  el.x = round(Math.min(p1.x, p2.x));
  el.y = round(Math.min(p1.y, p2.y));
  el.w = round(Math.abs(p2.x - p1.x));
  el.h = round(Math.abs(p2.y - p1.y));
  el['line.flipH'] = p1.x > p2.x;
  el['line.flipV'] = p1.y > p2.y;
}

// --- snapping ---
function snapGrid(v) {
  const g = ui.grid.size;
  return Math.round(v / g) * g;
}
function snapCandidates(excludeIds) {
  const xs = [0, slideW() / 2, slideW()], ys = [0, slideH() / 2, slideH()];
  for (const e of layout().elements) {
    if (excludeIds.includes(e.id)) continue;
    xs.push(e.x, e.x + e.w / 2, e.x + e.w);
    ys.push(e.y, e.y + e.h / 2, e.y + e.h);
  }
  return { xs, ys };
}
function bestSnap(points, cands, tol) {
  let best = null;
  for (const p of points) for (const c of cands) {
    const d = c - p;
    if (Math.abs(d) <= tol && (!best || Math.abs(d) < Math.abs(best.d))) best = { d, at: c };
  }
  return best;
}
function showGuides(gx, gy) {
  const slide = $('#slide');
  $$('.guide', slide).forEach((g) => g.remove());
  if (gx !== null && gx !== undefined) slide.append(h('div', { class: 'guide v', style: { left: gx * ui.ppi + 'px' } }));
  if (gy !== null && gy !== undefined) slide.append(h('div', { class: 'guide h', style: { top: gy * ui.ppi + 'px' } }));
}

// --- pointer interaction ---
let drag = null;

function slidePoint(ev) {
  const r = $('#slide').getBoundingClientRect();
  return { x: (ev.clientX - r.left) / ui.ppi, y: (ev.clientY - r.top) / ui.ppi };
}

function onStagePointerDown(ev) {
  if (ev.button !== 0) return;
  const slide = $('#slide');
  slide.focus({ preventScroll: true });
  const p = slidePoint(ev);
  const handle = ev.target.closest('[data-handle]');
  if (handle) {
    const el = selected()[0];
    drag = { mode: handle.dataset.handle.startsWith('p') ? 'end' : 'resize', handle: handle.dataset.handle, start: p, orig: clone(el), id: el.id, moved: false };
    slide.setPointerCapture(ev.pointerId);
    ev.preventDefault();
    return;
  }
  const elDiv = ev.target.closest('.el');
  if (elDiv && slide.contains(elDiv)) {
    const id = elDiv.dataset.id;
    if (ev.shiftKey || ev.ctrlKey || ev.metaKey) {
      ui.sel = ui.sel.includes(id) ? ui.sel.filter((s) => s !== id) : [...ui.sel, id];
    } else if (!ui.sel.includes(id)) {
      ui.sel = [id];
    }
    renderSelectionChange();
    const movable = selected().filter((e) => !e['ui.locked']);
    if (movable.length && ui.sel.includes(id)) {
      drag = { mode: 'move', start: p, orig: movable.map((e) => ({ id: e.id, x: e.x, y: e.y, w: e.w, h: e.h })), primary: id, moved: false };
      slide.setPointerCapture(ev.pointerId);
    }
    ev.preventDefault();
    return;
  }
  // empty area: marquee
  if (!(ev.shiftKey || ev.ctrlKey || ev.metaKey)) ui.sel = [];
  renderSelectionChange();
  drag = { mode: 'marquee', start: p, base: [...ui.sel], moved: false };
  slide.setPointerCapture(ev.pointerId);
}

function onStagePointerMove(ev) {
  const p = slidePoint(ev);
  $('#statusLeft').textContent = `x ${p.x.toFixed(2)} in   y ${p.y.toFixed(2)} in` + statusSelection();
  if (!drag) return;
  const dx = p.x - drag.start.x, dy = p.y - drag.start.y;
  if (!drag.moved && Math.hypot(dx, dy) * ui.ppi < 2) return;
  drag.moved = true;
  const snapOn = ui.grid.snap && !ev.altKey;
  const tol = 6 / ui.ppi;

  if (drag.mode === 'move') {
    const ids = drag.orig.map((o) => o.id);
    const prim = drag.orig.find((o) => o.id === drag.primary) || drag.orig[0];
    let ddx = dx, ddy = dy, gx = null, gy = null;
    if (snapOn) {
      const nx = prim.x + dx, ny = prim.y + dy;
      const c = snapCandidates(ids);
      const sx = bestSnap([nx, nx + prim.w / 2, nx + prim.w], c.xs, tol);
      const sy = bestSnap([ny, ny + prim.h / 2, ny + prim.h], c.ys, tol);
      if (sx) { ddx = dx + sx.d; gx = sx.at; } else if (ui.grid.show) ddx = snapGrid(nx) - prim.x;
      if (sy) { ddy = dy + sy.d; gy = sy.at; } else if (ui.grid.show) ddy = snapGrid(ny) - prim.y;
    }
    if (ev.shiftKey) { if (Math.abs(ddx) > Math.abs(ddy)) ddy = 0; else ddx = 0; }
    for (const o of drag.orig) {
      const el = elById(o.id);
      el.x = round(o.x + ddx);
      el.y = round(o.y + ddy);
      positionDiv(el);
    }
    showGuides(gx, gy);
    renderSelection();
  } else if (drag.mode === 'resize') {
    const el = elById(drag.id), o = drag.orig, hd = drag.handle;
    let x1 = o.x, y1 = o.y, x2 = o.x + o.w, y2 = o.y + o.h;
    const sn = (v, axis) => {
      if (!snapOn) return v;
      const c = snapCandidates([el.id]);
      const s = bestSnap([v], axis === 'x' ? c.xs : c.ys, tol);
      return s ? s.at : ui.grid.show ? snapGrid(v) : v;
    };
    if (hd.includes('w')) x1 = sn(o.x + dx, 'x');
    if (hd.includes('e')) x2 = sn(o.x + o.w + dx, 'x');
    if (hd.includes('n')) y1 = sn(o.y + dy, 'y');
    if (hd.includes('s')) y2 = sn(o.y + o.h + dy, 'y');
    const min = 0.05;
    if (x2 - x1 < min) { if (hd.includes('w')) x1 = x2 - min; else x2 = x1 + min; }
    if (y2 - y1 < min) { if (hd.includes('n')) y1 = y2 - min; else y2 = y1 + min; }
    const keep = Boolean(el.kind === 'picture' && el['ui.lockAspect']) !== ev.shiftKey;
    if (keep && hd.length === 2 && o.w > 0 && o.h > 0) {
      const ratio = o.w / o.h;
      let nw = x2 - x1, nh = y2 - y1;
      if (nw / nh > ratio) nh = nw / ratio; else nw = nh * ratio;
      if (hd.includes('w')) x1 = x2 - nw; else x2 = x1 + nw;
      if (hd.includes('n')) y1 = y2 - nh; else y2 = y1 + nh;
    }
    el.x = round(x1); el.y = round(y1); el.w = round(x2 - x1); el.h = round(y2 - y1);
    rerenderElement(el);
    renderSelection();
  } else if (drag.mode === 'end') {
    const el = elById(drag.id);
    const [o1, o2] = lineEnds(drag.orig);
    let q = { x: (drag.handle === 'p1' ? o1.x : o2.x) + dx, y: (drag.handle === 'p1' ? o1.y : o2.y) + dy };
    const other = drag.handle === 'p1' ? o2 : o1;
    if (ev.shiftKey) {
      const ang = Math.atan2(q.y - other.y, q.x - other.x);
      const step = Math.PI / 4;
      const a = Math.round(ang / step) * step;
      const len = Math.hypot(q.x - other.x, q.y - other.y);
      q = { x: other.x + Math.cos(a) * len, y: other.y + Math.sin(a) * len };
    } else if (snapOn) {
      const c = snapCandidates([el.id]);
      const sx = bestSnap([q.x], c.xs, tol), sy = bestSnap([q.y], c.ys, tol);
      q = { x: sx ? sx.at : ui.grid.show ? snapGrid(q.x) : q.x, y: sy ? sy.at : ui.grid.show ? snapGrid(q.y) : q.y };
    }
    if (drag.handle === 'p1') setLineEnds(el, q, other); else setLineEnds(el, other, q);
    rerenderElement(el);
    renderSelection();
  } else if (drag.mode === 'marquee') {
    const x = Math.min(p.x, drag.start.x), y = Math.min(p.y, drag.start.y);
    const w = Math.abs(dx), hh = Math.abs(dy);
    let m = $('#slide .marquee');
    if (!m) { m = h('div', { class: 'marquee' }); $('#slide').append(m); }
    Object.assign(m.style, { left: x * ui.ppi + 'px', top: y * ui.ppi + 'px', width: w * ui.ppi + 'px', height: hh * ui.ppi + 'px' });
    const hit = layout().elements.filter((e) => e.x < x + w && e.x + e.w > x && e.y < y + hh && e.y + e.h > y).map((e) => e.id);
    ui.sel = Array.from(new Set([...drag.base, ...hit]));
    renderSelection();
  }
  if (drag.mode !== 'marquee') updateFormatGeometryFields();
}

function onStagePointerUp() {
  if (!drag) return;
  const d = drag;
  drag = null;
  showGuides(null, null);
  $$('#slide .marquee').forEach((m) => m.remove());
  if (d.moved && d.mode !== 'marquee') {
    commit();
    renderStage();
    renderLayers();
    renderPanel();
    renderThumb(ui.layoutIdx);
  } else if (d.mode === 'marquee') {
    renderSelectionChange();
  }
}

function positionDiv(el) {
  const div = $(`#slide .el[data-id="${el.id}"]`);
  if (!div) return;
  div.style.left = el.x * ui.ppi + 'px';
  div.style.top = el.y * ui.ppi + 'px';
}
function rerenderElement(el) {
  const div = $(`#slide .el[data-id="${el.id}"]`);
  if (div) div.replaceWith(renderElement(el, ui.ppi, true));
}

function renderSelectionChange() {
  renderSelection();
  renderLayers();
  if (ui.tab === 'format') renderPanel();
  updateToolbar();
  $('#statusLeft').textContent = statusSelection().trim();
}

function statusSelection() {
  const s = selected();
  if (!s.length) return '';
  if (s.length > 1) return `   ·   ${s.length} selected`;
  const e = s[0];
  return `   ·   ${e.name}: ${e.x.toFixed(2)}, ${e.y.toFixed(2)}  ${e.w.toFixed(2)} × ${e.h.toFixed(2)} in`;
}

// ------------------------------------------------------------------------------------------
// editing operations
// ------------------------------------------------------------------------------------------
function hasTitle(lay, exceptId) {
  return lay.elements.some((e) => e.id !== exceptId && e.kind === 'placeholder' && (e['ph.type'] === 'title' || e['ph.type'] === 'ctrTitle'));
}

function insertElement(kind, props = {}) {
  if (kind === 'placeholder' && (props['ph.type'] === 'title' || props['ph.type'] === 'ctrTitle') && hasTitle(layout())) {
    toast('A layout can have only one title placeholder.', true);
    return null;
  }
  const el = newElement(kind, props);
  layout().elements.push(el);
  ui.sel = [el.id];
  commit();
  renderAll();
  return el;
}

async function insertPictureFromFile(file, at) {
  if (!file || !file.type.startsWith('image/')) return;
  const url = await readFileAsDataURL(file);
  const sz = await imageSize(url);
  const maxW = slideW() * 0.45, maxH = slideH() * 0.5;
  const s = Math.min(maxW / sz.w, maxH / sz.h);
  const w = round(sz.w * s), hh = round(sz.h * s);
  const x = at ? at.x - w / 2 : (slideW() - w) / 2, y = at ? at.y - hh / 2 : (slideH() - hh) / 2;
  insertElement('picture', { 'picture.src': 'asset:' + addAsset(url), x: round(x), y: round(y), w, h: hh, name: undefined,
    'picture.alt': file.name.replace(/\.[^.]+$/, '') });
}

function deleteSelected() {
  if (!ui.sel.length) return;
  layout().elements = layout().elements.filter((e) => !ui.sel.includes(e.id));
  ui.sel = [];
  commit();
  renderAll();
}

function duplicateSelected(offset = 0.2) {
  const sel = selected();
  if (!sel.length) return;
  const els = layout().elements;
  const copies = [];
  for (const e of sel) {
    if (e.kind === 'placeholder' && (e['ph.type'] === 'title' || e['ph.type'] === 'ctrTitle')) {
      toast('Skipped the title placeholder: a layout can have only one.', true);
      continue;
    }
    const c = { ...clone(e), id: uid() };
    c.x = round(c.x + offset); c.y = round(c.y + offset);
    c.name = uniqueName(e.name.replace(/\s+\d+$/, ''), els);
    els.push(c);
    copies.push(c.id);
  }
  if (!copies.length) return;
  ui.sel = copies;
  commit();
  renderAll();
}

function copySelected() {
  const sel = selected();
  if (!sel.length) return;
  ui.clipboard = { layoutId: layout().id, items: clone(sel) };
  toast(`Copied ${sel.length} element${sel.length > 1 ? 's' : ''}`);
}
function paste() {
  if (!ui.clipboard) return;
  const same = ui.clipboard.layoutId === layout().id;
  const els = layout().elements;
  const ids = [];
  for (const e of ui.clipboard.items) {
    if (e.kind === 'placeholder' && (e['ph.type'] === 'title' || e['ph.type'] === 'ctrTitle') && hasTitle(layout())) {
      toast('Skipped a title placeholder: this layout already has one.', true);
      continue;
    }
    const c = { ...clone(e), id: uid() };
    if (same) { c.x = round(c.x + 0.2); c.y = round(c.y + 0.2); }
    if (els.some((x) => x.name === c.name)) c.name = uniqueName(c.name.replace(/\s+\d+$/, ''), els);
    els.push(c);
    ids.push(c.id);
  }
  ui.sel = ids;
  commit();
  renderAll();
}

function zorder(cmd) {
  const els = layout().elements;
  const selSet = new Set(ui.sel);
  if (!selSet.size) return;
  if (cmd === 'toFront') layout().elements = [...els.filter((e) => !selSet.has(e.id)), ...els.filter((e) => selSet.has(e.id))];
  else if (cmd === 'toBack') layout().elements = [...els.filter((e) => selSet.has(e.id)), ...els.filter((e) => !selSet.has(e.id))];
  else if (cmd === 'forward') {
    for (let i = els.length - 2; i >= 0; i--) if (selSet.has(els[i].id) && !selSet.has(els[i + 1].id)) [els[i], els[i + 1]] = [els[i + 1], els[i]];
  } else if (cmd === 'backward') {
    for (let i = 1; i < els.length; i++) if (selSet.has(els[i].id) && !selSet.has(els[i - 1].id)) [els[i], els[i - 1]] = [els[i - 1], els[i]];
  }
  commit();
  renderAll();
}

function align(cmd) {
  const sel = selected().filter((e) => !e['ui.locked']);
  if (!sel.length) return;
  let b;
  if (selected().length === 1) b = { x1: 0, y1: 0, x2: slideW(), y2: slideH() };
  else b = { x1: Math.min(...selected().map((e) => e.x)), y1: Math.min(...selected().map((e) => e.y)),
    x2: Math.max(...selected().map((e) => e.x + e.w)), y2: Math.max(...selected().map((e) => e.y + e.h)) };
  if (cmd === 'distH' || cmd === 'distV') {
    if (sel.length < 3) { toast('Select three or more elements to distribute.'); return; }
    const hz = cmd === 'distH';
    const s = [...sel].sort((a, c) => (hz ? a.x - c.x : a.y - c.y));
    const total = s.reduce((acc, e) => acc + (hz ? e.w : e.h), 0);
    const span = hz ? b.x2 - b.x1 : b.y2 - b.y1;
    const gap = (span - total) / (s.length - 1);
    let pos = hz ? b.x1 : b.y1;
    for (const e of s) { if (hz) e.x = round(pos); else e.y = round(pos); pos += (hz ? e.w : e.h) + gap; }
  } else {
    for (const e of sel) {
      if (cmd === 'alignLeft') e.x = round(b.x1);
      if (cmd === 'alignCenter') e.x = round((b.x1 + b.x2) / 2 - e.w / 2);
      if (cmd === 'alignRight') e.x = round(b.x2 - e.w);
      if (cmd === 'alignTop') e.y = round(b.y1);
      if (cmd === 'alignMiddle') e.y = round((b.y1 + b.y2) / 2 - e.h / 2);
      if (cmd === 'alignBottom') e.y = round(b.y2 - e.h);
    }
  }
  commit();
  renderAll();
}

function nudge(dx, dy) {
  const sel = selected().filter((e) => !e['ui.locked']);
  if (!sel.length) return;
  for (const e of sel) { e.x = round(e.x + dx); e.y = round(e.y + dy); }
  renderStage();
  updateFormatGeometryFields();
  commitSoon();
}
const commitSoon = debounce(() => { commit(); renderLayers(); renderThumb(ui.layoutIdx); }, 400);

function setProp(els, key, value) {
  for (const el of els) {
    if (key === 'ph.type' && el.kind === 'placeholder') {
      if ((value === 'title' || value === 'ctrTitle') && hasTitle(layout(), el.id)) {
        toast('A layout can have only one title placeholder.', true);
        return false;
      }
      // keep the prompt in step with the type if the user never customised it
      const oldDefault = effectiveDefault(FIELD['ph.prompt'], el);
      const promptWasDefault = el['ph.prompt'] === oldDefault;
      const autoName = new RegExp('^' + phLabel(el['ph.type']).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + ' \\d+$').test(el.name || '');
      el['ph.type'] = value;
      if (promptWasDefault) el['ph.prompt'] = effectiveDefault(FIELD['ph.prompt'], el);
      if (autoName) el.name = uniqueName(phLabel(value), layout().elements.filter((e) => e !== el));
      continue;
    }
    el[key] = value;
  }
  return true;
}

// ------------------------------------------------------------------------------------------
// layouts
// ------------------------------------------------------------------------------------------
function addLayout(preset) {
  const lay = newLayout(uniqueLayoutName(preset), LAYOUT_PRESETS[preset]());
  doc.layouts.splice(ui.layoutIdx + 1, 0, lay);
  ui.layoutIdx++;
  ui.sel = [];
  commit();
  renderAll();
}
function uniqueLayoutName(base) {
  const names = new Set(doc.layouts.map((l) => l.name));
  if (!names.has(base)) return base;
  let i = 2;
  while (names.has(`${base} ${i}`)) i++;
  return `${base} ${i}`;
}
function duplicateLayout() {
  const c = clone(layout());
  c.id = uid('L');
  c.name = uniqueLayoutName(c.name);
  c.elements.forEach((e) => (e.id = uid()));
  doc.layouts.splice(ui.layoutIdx + 1, 0, c);
  ui.layoutIdx++;
  ui.sel = [];
  commit();
  renderAll();
}
function deleteLayout() {
  if (doc.layouts.length <= 1) { toast('A template needs at least one layout.', true); return; }
  if (!confirm(`Delete layout “${layout().name}”?`)) return;
  doc.layouts.splice(ui.layoutIdx, 1);
  ui.layoutIdx = Math.max(0, ui.layoutIdx - 1);
  ui.sel = [];
  commit();
  renderAll();
}
function moveLayout(delta) {
  const i = ui.layoutIdx, j = i + delta;
  if (j < 0 || j >= doc.layouts.length) return;
  [doc.layouts[i], doc.layouts[j]] = [doc.layouts[j], doc.layouts[i]];
  ui.layoutIdx = j;
  commit();
  renderAll();
}
function selectLayout(i) {
  if (i === ui.layoutIdx) return;
  ui.layoutIdx = i;
  ui.sel = [];
  renderAll();
}

// ------------------------------------------------------------------------------------------
// left sidebar
// ------------------------------------------------------------------------------------------
function renderLayoutList() {
  const list = $('#layoutList');
  list.innerHTML = '';
  doc.layouts.forEach((lay, i) => {
    const thumb = h('div', { class: 'thumb' });
    const item = h('li', { class: 'layout-item' + (i === ui.layoutIdx ? ' active' : ''), 'data-idx': i, title: lay.name,
      onclick: () => selectLayout(i) },
    h('span', { class: 'num' }, i + 1), thumb, h('span', { class: 'lname' }, lay.name));
    list.append(item);
  });
  doc.layouts.forEach((_, i) => renderThumb(i));
}
function renderThumb(i) {
  const item = $(`#layoutList .layout-item[data-idx="${i}"]`);
  if (!item) return;
  const thumb = $('.thumb', item);
  const ppi = 96 / Math.max(slideW(), slideH() * 1.3);
  renderSlideInto(thumb, doc.layouts[i], ppi, false);
  $('.lname', item).textContent = doc.layouts[i].name;
}

function renderPalette() {
  const pal = $('#insertPalette');
  pal.innerHTML = '';
  const basic = h('div', { class: 'palette-grid' });
  const btn = (ico, label, onclick, title) => h('button', { onclick, title: title || label }, h('span', { class: 'ico' }, ico), label);
  basic.append(
    btn('T', 'Text box', () => insertElement('textbox'), 'Fixed text that appears on every slide using this layout'),
    shapeMenuButton(),
    btn('╱', 'Line', () => insertElement('line')),
    btn('▣', 'Picture…', () => $('#filePicture').click(), 'Fixed picture such as a logo (you can also drop or paste an image onto the slide)'),
  );
  pal.append(h('div', { class: 'palette-label' }, 'Fixed elements'), basic);
  const phs = h('div', { class: 'palette-grid' });
  const icons = { title: 'H', ctrTitle: 'H', subTitle: 'h', body: '≡', obj: '⊞', pic: '🖼', tbl: '▦', chart: '📊', dt: '📅', ftr: '_', sldNum: '#' };
  for (const [t, label] of SCHEMA.placeholderTypes) {
    phs.append(btn(icons[t] || '⬚', label, () => insertElement('placeholder', { 'ph.type': t }),
      `${label} placeholder: filled in on each slide, inherits this layout's formatting`));
  }
  pal.append(h('div', { class: 'palette-label' }, 'Placeholders (filled in per slide)'), phs);
}

function shapeIcon(type, w = 30, hh = 20) {
  const g = Shapes.shapePath(type, w - 4, hh - 4);
  return `<svg width="${w}" height="${hh + 4}" viewBox="-2 -2 ${w} ${hh + 4}"><path d="${g.d}" ${g.evenodd ? 'fill-rule="evenodd"' : ''} fill="#cfe0ff" stroke="#2563eb" stroke-width="1"/></svg>`;
}

function shapeMenuButton() {
  const wrap = h('div', { class: 'menu-wrap' });
  const pop = h('div', { class: 'menu shape-pop', hidden: true, style: { left: '0', right: 'auto' } });
  for (const [t, label] of SCHEMA.shapeTypes) {
    pop.append(h('button', { title: label, html: shapeIcon(t), onclick: (e) => { e.stopPropagation(); pop.hidden = true; insertElement('shape', { 'shape.type': t }); } }));
  }
  const b = h('button', { title: 'Insert a shape', style: { width: '100%' }, onclick: (e) => { e.stopPropagation(); closeMenus(pop); pop.hidden = !pop.hidden; } },
    h('span', { class: 'ico' }, '◆'), 'Shape ▾');
  wrap.append(b, pop);
  return wrap;
}

function closeMenus(except) {
  $$('.menu').forEach((m) => { if (m !== except) m.hidden = true; });
}

function renderLayers() {
  const list = $('#layerList');
  list.innerHTML = '';
  const els = layout().elements;
  if (!els.length) {
    list.append(h('li', { class: 'empty-note' }, 'No elements yet. Use Insert above.'));
    return;
  }
  [...els].reverse().forEach((el) => {
    const li = h('li', { class: ui.sel.includes(el.id) ? 'selected' : '', draggable: 'true', 'data-id': el.id, title: kindLabel(el) },
      h('span', { class: 'ico' }, el.kind === 'placeholder' ? '⬚' : SCHEMA.kinds[el.kind].icon),
      h('span', { class: 'lname' }, el.name || kindLabel(el)),
      el.kind === 'placeholder' ? h('span', { class: 'tag' }, phLabel(el['ph.type'])) : null,
      h('button', { class: 'lock' + (el['ui.locked'] ? ' on' : ''), title: el['ui.locked'] ? 'Unlock' : 'Lock position',
        onclick: (e) => { e.stopPropagation(); el['ui.locked'] = !el['ui.locked']; commit(); renderAll(); } }, el['ui.locked'] ? '🔒' : '🔓'));
    li.addEventListener('click', (e) => {
      if (e.shiftKey || e.ctrlKey || e.metaKey) ui.sel = ui.sel.includes(el.id) ? ui.sel.filter((s) => s !== el.id) : [...ui.sel, el.id];
      else ui.sel = [el.id];
      renderSelectionChange();
    });
    li.addEventListener('dragstart', (e) => { e.dataTransfer.setData('text/x-layer', el.id); e.dataTransfer.effectAllowed = 'move'; });
    li.addEventListener('dragover', (e) => { if (e.dataTransfer.types.includes('text/x-layer')) { e.preventDefault(); li.classList.add('drag-over'); } });
    li.addEventListener('dragleave', () => li.classList.remove('drag-over'));
    li.addEventListener('drop', (e) => {
      e.preventDefault();
      li.classList.remove('drag-over');
      const id = e.dataTransfer.getData('text/x-layer');
      if (!id || id === el.id) return;
      const arr = layout().elements;
      const moving = arr.find((x) => x.id === id);
      arr.splice(arr.indexOf(moving), 1);
      // list is shown front-first: dropping on an item puts the dragged one just in front of it
      arr.splice(arr.indexOf(el) + 1, 0, moving);
      commit();
      renderAll();
    });
    list.append(li);
  });
}

// ------------------------------------------------------------------------------------------
// right panel: forms
// ------------------------------------------------------------------------------------------
function visible(f, target) {
  if (!f.showIf) return true;
  return Object.entries(f.showIf).every(([k, vals]) => vals.includes(target[k]));
}

/**
 * Build a field control.
 *  get(): current value ("__mixed__" for mixed selections)
 *  set(value, final): apply; final=true means commit (change), false = live (input)
 */
function fieldControl(f, get, set, opts = {}) {
  const v = get();
  const mixed = v === '__mixed__';
  const wrap = h('div', { class: 'field' + (f.type === 'textarea' || f.type === 'image' || f.wide ? ' wide' : '') + (f.type === 'checkbox' ? ' checkbox' : '') });
  if (opts.markSet && !mixed && opts.markSet()) wrap.classList.add('is-set');
  const label = h('label', {}, f.label);
  const id = uid('f');
  label.setAttribute('for', id);
  let control;

  const num = (s) => (s === '' ? '' : Number(s));
  switch (f.type) {
    case 'text': case 'font': {
      control = h('input', { id, type: 'text', value: mixed ? '' : v ?? '', placeholder: mixed ? 'mixed' : f.hint && f.type === 'font' ? 'Theme font' : '', class: mixed ? 'mixed' : '' });
      if (f.type === 'font') control.setAttribute('list', 'fontList');
      control.addEventListener('input', () => set(control.value, false));
      control.addEventListener('change', () => set(control.value, true));
      break;
    }
    case 'textarea': {
      control = h('textarea', { id, rows: 3, placeholder: mixed ? 'mixed' : '', class: mixed ? 'mixed' : '' });
      control.value = mixed ? '' : v ?? '';
      // Tab / Shift+Tab indent or outdent the current lines (outline level), like PowerPoint
      control.addEventListener('keydown', (e) => {
        if (e.key !== 'Tab' || e.ctrlKey || e.altKey || e.metaKey) return;
        e.preventDefault();
        const ta = control, val = ta.value;
        const start = val.lastIndexOf('\n', ta.selectionStart - 1) + 1;
        let end = val.indexOf('\n', ta.selectionEnd);
        if (end === -1) end = val.length;
        const lines = val.slice(start, end).split('\n');
        const out = lines.map((ln) => (e.shiftKey ? ln.replace(/^\t/, '') : (ln.match(/^\t*/)[0].length < 4 ? '\t' + ln : ln)));
        const replaced = out.join('\n');
        ta.value = val.slice(0, start) + replaced + val.slice(end);
        ta.selectionStart = start;
        ta.selectionEnd = start + replaced.length;
        set(ta.value, false);
      });
      control.addEventListener('input', () => set(control.value, false));
      control.addEventListener('change', () => set(control.value, true));
      break;
    }
    case 'number': {
      const inp = h('input', { id, type: 'number', step: f.step ?? 'any', value: mixed || blank(v) ? '' : v,
        placeholder: mixed ? 'mixed' : f.allowEmpty ? opts.inheritHint ?? 'inherit' : '', class: mixed ? 'mixed' : '' });
      if (f.min !== undefined) inp.min = f.min;
      if (f.max !== undefined) inp.max = f.max;
      const parse = () => {
        if (inp.value === '') return f.allowEmpty ? '' : null;
        let n = Number(inp.value);
        if (Number.isNaN(n)) return null;
        if (f.min !== undefined) n = Math.max(f.min, n);
        if (f.max !== undefined) n = Math.min(f.max, n);
        return n;
      };
      inp.addEventListener('input', () => { const n = parse(); if (n !== null) set(n, false); });
      inp.addEventListener('change', () => { const n = parse(); if (n !== null) { set(n, true); if (inp.value !== '' && Number(inp.value) !== n) inp.value = n; } });
      inp.dataset.key = f.key;
      control = h('div', { class: 'row' }, inp, f.unit ? h('span', { class: 'unit' }, f.unit) : null);
      break;
    }
    case 'select': {
      control = h('select', { id });
      if (mixed) control.append(h('option', { value: '__mixed__', selected: true }, '— mixed —'));
      const opts = options(f);
      if (!mixed && !blank(v) && !opts.some(([val]) => String(val) === String(v))) control.append(h('option', { value: v, selected: true }, `${v} (from file)`));
      for (const [val, lab] of opts) control.append(h('option', { value: val, selected: !mixed && String(v) === String(val) }, lab));
      control.addEventListener('change', () => set(control.value, true, true));
      break;
    }
    case 'tri': {
      control = h('div', { class: 'seg', id });
      for (const [val, lab] of [['', 'Inherit'], [true, 'On'], [false, 'Off']]) {
        const on = !mixed && (v === val || (val === '' && blank(v)));
        control.append(h('button', { class: on ? 'on' : '', type: 'button', onclick: () => set(val, true, true) }, lab));
      }
      break;
    }
    case 'checkbox': {
      control = h('input', { id, type: 'checkbox' });
      control.checked = !mixed && !!v;
      control.indeterminate = mixed;
      control.addEventListener('change', () => set(control.checked, true, true));
      break;
    }
    case 'color': {
      const isEmpty = !mixed && blank(v);
      const shown = mixed || isEmpty ? opts.inheritColor || '#000000' : v;
      const picker = h('input', { type: 'color', value: normalizeHex(shown) || '#000000', id });
      const text = h('input', { type: 'text', value: mixed ? '' : isEmpty ? '' : v, placeholder: mixed ? 'mixed' : isEmpty ? '—' : '', maxlength: 7, spellcheck: 'false' });
      picker.disabled = isEmpty && f.allowEmpty;
      picker.addEventListener('input', () => { text.value = picker.value.toUpperCase(); set(picker.value.toUpperCase(), false); });
      picker.addEventListener('change', () => set(picker.value.toUpperCase(), true));
      text.addEventListener('change', () => {
        const hx = normalizeHex(text.value);
        if (hx) { picker.value = hx; set(hx.toUpperCase(), true, f.allowEmpty && isEmpty); } else if (text.value === '' && f.allowEmpty) set('', true, true);
        else text.value = v || '';
      });
      const row = h('div', { class: 'row color-row' }, picker, text);
      if (f.allowEmpty) {
        const cb = h('input', { type: 'checkbox' });
        cb.checked = isEmpty;
        cb.addEventListener('change', () => set(cb.checked ? '' : normalizeHex(picker.value).toUpperCase(), true, true));
        row.append(h('label', { class: 'inh', title: 'Inherit from the master / theme' }, cb, 'inherit'));
      }
      control = row;
      break;
    }
    case 'image': {
      const url = mixed ? '' : assetUrl(v);
      const thumbEl = h('div', { class: 'img-thumb', style: { backgroundImage: url ? `url("${url}")` : 'none' } });
      const choose = h('button', { type: 'button', onclick: () => pickImage((dataUrl) => set('asset:' + addAsset(dataUrl), true, true, dataUrl)) }, url ? 'Replace…' : 'Choose…');
      const extra = opts.imageExtra ? opts.imageExtra() : null;
      control = h('div', { class: 'img-field' }, thumbEl, h('div', { class: 'row', style: { flexWrap: 'wrap' } }, choose, extra));
      break;
    }
    case 'info': {
      const box = h('div', { class: 'field info' }, h('div', { class: 'info-title' }, mixed ? 'Kept from the original file' : v || f.label),
        f.hint ? h('div', { class: 'hint' }, f.hint) : null);
      return box;
    }
    default:
      control = h('span', {}, String(v));
  }
  wrap.append(label, control);
  if (f.hint && f.type !== 'font') wrap.append(h('div', { class: 'hint' }, f.hint));
  return wrap;
}

function normalizeHex(s) {
  if (!s) return null;
  let t = String(s).trim().replace(/^#/, '');
  if (/^[0-9a-f]{3}$/i.test(t)) t = t.split('').map((c) => c + c).join('');
  return /^[0-9a-f]{6}$/i.test(t) ? '#' + t.toUpperCase() : null;
}

let imagePickCb = null;
function pickImage(cb) {
  imagePickCb = cb;
  $('#fileImageField').value = '';
  $('#fileImageField').click();
}

function groupSection(groupKey, label, fieldNodes) {
  const det = h('details', { class: 'group', 'data-group': groupKey });
  if (ui.openGroups[groupKey]) det.open = true;
  det.addEventListener('toggle', () => (ui.openGroups[groupKey] = det.open));
  det.append(h('summary', {}, label), h('div', { class: 'fields' }, fieldNodes));
  return det;
}

function renderPanel() {
  const panel = $('#panel');
  const scroll = panel.scrollTop;
  panel.innerHTML = '';
  $$('#tabs button').forEach((b) => b.classList.toggle('active', b.dataset.tab === ui.tab));
  if (ui.tab === 'format') renderFormatPanel(panel);
  else if (ui.tab === 'layout') renderLayoutPanel(panel);
  else if (ui.tab === 'defaults') renderDefaultsPanel(panel);
  else renderTemplatePanel(panel);
  panel.scrollTop = scroll;
}

function renderFormatPanel(panel) {
  const sel = selected();
  if (!sel.length) {
    panel.append(h('div', { class: 'panel-head' }, h('div', { class: 'title' }, 'Nothing selected')));
    panel.append(h('div', { class: 'panel-note', html:
      'Select an element on the slide to format it, or insert one from the left.<br><br>' +
      '<b>Placeholders</b> are the boxes people fill in on each slide (title, body text, pictures…). Their font, bullets, colors and position become the defaults for every slide that uses this layout.<br><br>' +
      '<b>Fixed elements</b> (text boxes, shapes, lines, pictures) are decoration that appears on every slide, such as a logo or a colored band.<br><br>' +
      'Shortcuts: <b>Del</b> delete · <b>Ctrl+D</b> duplicate · <b>Ctrl+C/V</b> copy/paste · arrows nudge (Shift = 10×) · <b>Alt</b>-drag disables snapping · <b>Shift</b>-drag constrains.' }));
    return;
  }
  const kinds = [...new Set(sel.map((e) => e.kind))];
  const title = sel.length === 1 ? sel[0].name || kindLabel(sel[0]) : `${sel.length} elements`;
  const sub = sel.length === 1 ? kindLabel(sel[0]) : kinds.map((k) => SCHEMA.kinds[k].label).join(', ');
  panel.append(h('div', { class: 'panel-head' }, h('div', { class: 'title', title }, title), h('span', { class: 'muted small' }, sub)));

  const dk = sel.length === 1 && sel[0].kind !== 'preserved' ? defaultKey(sel[0]) : null;
  if (dk) {
    panel.append(h('div', { class: 'panel-actions' },
      h('button', { class: 'small', title: 'New elements of this type will start with this formatting', onclick: () => {
        saveAsDefault(sel[0]);
        toast(`Saved as the default for new ${defaultKeys().find((d) => d[0] === dk)[1].toLowerCase()} elements`);
      } }, '★ Set as default'),
      h('button', { class: 'small', title: 'Reset formatting to the defaults for this type', onclick: () => {
        resetToDefault(sel[0]);
        commit(); renderAll();
      } }, '↺ Reset formatting')));
  }

  const fields = SCHEMA.fields.filter((f) => kinds.every((k) => appliesTo(f, k)) && !(sel.length > 1 && f.key === 'name'));
  const valueOf = (key) => {
    const vals = sel.map((e) => e[key]);
    return vals.every((x) => JSON.stringify(x) === JSON.stringify(vals[0])) ? vals[0] : '__mixed__';
  };
  const target = Object.fromEntries(fields.map((f) => [f.key, valueOf(f.key)]));
  for (const [gk, glabel] of SCHEMA.groups) {
    const gf = fields.filter((f) => f.group === gk && visible(f, target));
    if (!gf.length) continue;
    const nodes = gf.map((f) => fieldControl(f, () => target[f.key], (val, final, rerenderPanel, dataUrl) => {
      if (val === '__mixed__') return;
      let v = val;
      if (f.type === 'select' && (v === 'true' || v === 'false')) v = v === 'true';
      if (!setProp(sel, f.key, v)) { renderPanel(); return; }
      if (f.key === 'picture.src' && dataUrl && sel.length === 1) fitPictureAspect(sel[0], dataUrl);
      if (final) commit();
      renderStage();
      if (final || f.key === 'name') renderLayers();
      if (final) renderThumb(ui.layoutIdx);
      if (rerenderPanel) renderPanel();
    }, {
      markSet: () => f.allowEmpty && !blank(target[f.key]),
      inheritHint: sel.length === 1 && f.allowEmpty ? fmtInherit(inherited(sel[0], f.key)) : undefined,
      inheritColor: sel.length === 1 ? normalizeHex(inherited(sel[0], f.key)) : undefined,
      imageExtra: f.key === 'picture.src' && sel.length === 1 && sel[0]['picture.src'] ? () => h('button', { type: 'button', class: 'small',
        title: 'Resize the frame to the image proportions', onclick: () => { fitPictureAspect(sel[0], assetUrl(sel[0]['picture.src']), true); } }, 'Fit frame to image') : null,
    }));
    panel.append(groupSection(gk, glabel, nodes));
  }
  if (sel.length === 1 && sel[0].kind === 'placeholder' && ['dt', 'ftr', 'sldNum'].includes(sel[0]['ph.type'])) {
    panel.append(h('div', { class: 'panel-note', html: 'Date, footer and slide-number placeholders appear on slides when <b>Insert ▸ Header &amp; Footer</b> is switched on in PowerPoint.' }));
  }
}

function fmtInherit(v) {
  if (blank(v)) return 'inherit';
  return `inherit (${typeof v === 'number' ? round(v, 2) : v})`;
}

async function fitPictureAspect(el, url, commitNow = false) {
  const sz = await imageSize(url);
  if (!sz.w || !sz.h) return;
  const ratio = sz.w / sz.h;
  el.h = round(el.w / ratio);
  if (commitNow) commit();
  renderAll();
}

function saveAsDefault(el) {
  const dk = defaultKey(el);
  const d = {};
  for (const f of fieldsFor(el.kind)) {
    if (f.noDefault || f.key === 'name' || f.key === 'x' || f.key === 'y') continue;
    d[f.key] = clone(el[f.key]);
  }
  doc.defaults[dk] = d;
  commit();
}
function resetToDefault(el) {
  for (const f of fieldsFor(el.kind)) {
    if (f.noDefault || ['name', 'x', 'y', 'w', 'h', 'text.content', 'picture.src'].includes(f.key)) continue;
    el[f.key] = effectiveDefault(f, el);
  }
}

function renderLayoutPanel(panel) {
  const lay = layout();
  panel.append(h('div', { class: 'panel-head' }, h('div', { class: 'title' }, lay.name), h('span', { class: 'muted small' }, `Layout ${ui.layoutIdx + 1} of ${doc.layouts.length}`)));
  const nodes = SCHEMA.layoutFields.filter((f) => visible(f, lay)).map((f) => fieldControl(f, () => lay[f.key], (val, final, rerender) => {
    lay[f.key] = val;
    if (f.key === 'bg.type' && val === 'library' && !bgEntry(lay['bg.library'])) lay['bg.library'] = Object.keys(doc.backgrounds || {})[0] || '';
    if (final) commit();
    renderStage();
    if (final || f.key === 'name') renderLayoutList();
    if (rerender) renderPanel();
  }));
  if (lay.src) {
    const same = doc.base && doc.base.info && doc.base.info.file === lay.src.file;
    const used = same && (doc.base.info.layoutsUsed || {})[lay.src.part];
    panel.append(h('div', { class: 'src-note' + (same ? '' : ' warn') }, same
      ? `Imported from ${doc.base.name}. Exporting edits the original layout in place: anything you don’t change stays exactly as it was.`
      : 'Imported from a file that is no longer the base template, so this layout will be rebuilt from its settings.'));
    if (used) panel.append(h('div', { class: 'src-note warn' }, `${used} slide(s) in ${doc.base.name} use this layout. Deleting its placeholders can move their content.`));
  }
  panel.append(groupSection('layoutProps', 'Layout settings', nodes));
  ui.openGroups.layoutProps = ui.openGroups.layoutProps ?? true;
  panel.lastChild.open = ui.openGroups.layoutProps;
  panel.append(h('div', { class: 'panel-actions' },
    h('button', { onclick: duplicateLayout }, '⧉ Duplicate'),
    h('button', { onclick: () => moveLayout(-1), disabled: ui.layoutIdx === 0 }, '↑ Move up'),
    h('button', { onclick: () => moveLayout(1), disabled: ui.layoutIdx === doc.layouts.length - 1 }, '↓ Move down'),
    h('button', { class: 'danger', onclick: deleteLayout }, '🗑 Delete')));
  const counts = {};
  for (const e of lay.elements) counts[kindLabel(e)] = (counts[kindLabel(e)] || 0) + 1;
  const dl = h('dl', { class: 'kv' });
  for (const [k, n] of Object.entries(counts)) dl.append(h('dt', {}, k), h('dd', {}, n));
  panel.append(h('div', { class: 'panel-note' }, 'Contents'), dl);
  panel.append(h('div', { class: 'panel-note', html: 'In PowerPoint, each layout appears under <b>Home ▸ New Slide</b> and <b>Home ▸ Layout</b>. “Show master slide graphics” controls whether shapes on the slide master (from a base template) show through.' }));
}

function renderDefaultsPanel(panel) {
  const keys = defaultKeys();
  if (!keys.some((k) => k[0] === ui.defaultsKey)) ui.defaultsKey = 'textbox';
  const dk = ui.defaultsKey;
  const kind = dk.startsWith('ph:') ? 'placeholder' : dk;
  const proto = { kind, 'ph.type': dk.startsWith('ph:') ? dk.slice(3) : undefined };
  panel.append(h('div', { class: 'panel-head' }, h('div', { class: 'title' }, 'Defaults for new elements')));
  panel.append(h('div', { class: 'panel-note' }, 'Pick an element type and set the formatting every new element of that type starts with. Existing elements are not changed unless you apply the defaults to them.'));
  const sel = h('select', { style: { width: 'calc(100% - 28px)', margin: '0 14px 8px' } });
  for (const [k, l] of keys) sel.append(h('option', { value: k, selected: k === dk }, l + (doc.defaults[k] ? '  ★' : '')));
  sel.addEventListener('change', () => { ui.defaultsKey = sel.value; renderPanel(); });
  panel.append(sel);

  const store = () => (doc.defaults[dk] = doc.defaults[dk] || {});
  const getVal = (f) => {
    const d = doc.defaults[dk];
    return d && f.key in d ? d[f.key] : schemaDefault(f, proto);
  };
  const target = {};
  const fields = fieldsFor(kind).filter((f) => !f.noDefault && !['name', 'x', 'y'].includes(f.key));
  for (const f of fields) target[f.key] = getVal(f);
  for (const [gk, glabel] of SCHEMA.groups) {
    const gf = fields.filter((f) => f.group === gk && visible(f, target));
    if (!gf.length) continue;
    panel.append(groupSection(gk, glabel, gf.map((f) => fieldControl(f, () => target[f.key], (val, final, rerender) => {
      let v = val;
      if (f.type === 'select' && (v === 'true' || v === 'false')) v = v === 'true';
      store()[f.key] = v;
      if (final) commit();
      if (rerender) renderPanel();
    }, { inheritHint: f.allowEmpty ? fmtInherit(inherited(proto, f.key)) : undefined, inheritColor: normalizeHex(inherited(proto, f.key)),
      markSet: () => doc.defaults[dk] && f.key in doc.defaults[dk] && JSON.stringify(doc.defaults[dk][f.key]) !== JSON.stringify(schemaDefault(f, proto)) }))));
  }
  const matches = (e) => defaultKey(e) === dk;
  const applyTo = (layouts) => {
    let n = 0;
    for (const l of layouts) for (const e of l.elements) if (matches(e)) {
      for (const f of fields) if (!['w', 'h', 'text.content', 'picture.src'].includes(f.key)) e[f.key] = clone(getVal(f));
      n++;
    }
    commit();
    renderAll();
    toast(n ? `Applied to ${n} element${n > 1 ? 's' : ''}` : 'No matching elements');
  };
  const selOne = selected().length === 1 && matches(selected()[0]) ? selected()[0] : null;
  panel.append(h('div', { class: 'panel-actions' },
    h('button', { class: 'small', disabled: !selOne, title: 'Copy formatting from the selected element', onclick: () => { saveAsDefault(selOne); renderPanel(); toast('Defaults copied from selection'); } }, 'Copy from selected'),
    h('button', { class: 'small', onclick: () => applyTo([layout()]) }, 'Apply to this layout'),
    h('button', { class: 'small', onclick: () => applyTo(doc.layouts) }, 'Apply to all layouts'),
    h('button', { class: 'small danger', disabled: !doc.defaults[dk], onclick: () => { delete doc.defaults[dk]; commit(); renderPanel(); } }, 'Reset')));
}

function renderTemplatePanel(panel) {
  panel.append(h('div', { class: 'panel-head' }, h('div', { class: 'title' }, 'Template settings')));
  // name
  const nameField = fieldControl({ key: 'name', label: 'Template name', type: 'text' }, () => doc.name, (v, final) => {
    doc.name = v; $('#docName').value = v; if (final) commit();
  });
  // slide size
  const sizeSel = { key: 'size', label: 'Slide size', type: 'select', options: SCHEMA.slideSizes.map((s) => [s[0], s[1]]) };
  const sizeNodes = [
    Object.assign(fieldControl(sizeSel, () => doc.slide.preset || 'custom', (v) => {
      const p = SCHEMA.slideSizes.find((s) => s[0] === v);
      if (p && p[2]) changeSlideSize(p[2], p[3], v); else { doc.slide.preset = 'custom'; commit(); renderPanel(); }
    }), { className: 'field wide' }),
    fieldControl({ key: 'w', label: 'Width', type: 'number', unit: 'in', step: 0.01, min: 1, max: 56 }, () => doc.slide.width, (v, final) => { if (final) changeSlideSize(v, doc.slide.height, 'custom'); }),
    fieldControl({ key: 'h', label: 'Height', type: 'number', unit: 'in', step: 0.01, min: 1, max: 56 }, () => doc.slide.height, (v, final) => { if (final) changeSlideSize(doc.slide.width, v, 'custom'); }),
  ];
  ui.openGroups.tpl = ui.openGroups.tpl ?? true;
  ui.openGroups.base = ui.openGroups.base ?? true;
  ui.openGroups.out = ui.openGroups.out ?? true;
  panel.append(groupSection('tpl', 'Document', [nameField, ...sizeNodes]));

  // base template
  const base = doc.base;
  const baseNodes = [];
  baseNodes.push(h('div', { class: 'field wide' },
    h('div', { class: 'hint' }, 'Optional. Start from an existing .pptx/.potx to reuse its slide master, theme colors and fonts. Your layouts are added after its own layouts (untick “Keep…” under Export to drop unused ones).'),
    base ? h('dl', { class: 'kv', style: { padding: '6px 0 0' } },
      h('dt', {}, 'File'), h('dd', { title: base.name }, base.name),
      h('dt', {}, 'Size'), h('dd', {}, `${base.info.width} × ${base.info.height} in`),
      h('dt', {}, 'Fonts'), h('dd', {}, `${base.info.theme.majorFont || '?'} / ${base.info.theme.minorFont || '?'}`),
      h('dt', {}, 'Layouts'), h('dd', { title: baseLayoutNames(base).join(', ') }, `${baseLayoutNames(base).length} (${baseLayoutNames(base).slice(0, 3).join(', ')}${baseLayoutNames(base).length > 3 ? '…' : ''})`),
      base.info.slides ? h('dt', {}, 'Slides') : null, base.info.slides ? h('dd', {}, `${base.info.slides} (kept)`) : null) : null,
    h('div', { class: 'row', style: { marginTop: '6px' } },
      h('button', { type: 'button', onclick: () => $('#fileBase').click() }, base ? 'Replace…' : 'Choose base template…'),
      h('button', { type: 'button', title: 'Open a PowerPoint file and edit its layouts', onclick: () => { $('#fileOpen').value = ''; $('#fileOpen').click(); } }, 'Import layouts…'),
      base ? h('button', { type: 'button', class: 'danger', onclick: () => { doc.base = null; commit(); renderAll(); } }, 'Remove') : null)));
  if (base && base.info.theme.colors) {
    const sw = h('div', { class: 'row', style: { gap: '3px', flexWrap: 'wrap' } });
    for (const [n, c] of Object.entries(base.info.theme.colors)) sw.append(h('span', { title: `${n} ${c}`, style: { width: '18px', height: '18px', borderRadius: '3px', background: c, boxShadow: 'inset 0 0 0 1px rgba(0,0,0,.15)' } }));
    baseNodes.push(h('div', { class: 'field wide' }, h('label', {}, 'Theme colors'), sw));
  }
  panel.append(groupSection('base', 'Base template', baseNodes));

  // saved backgrounds
  const lib = doc.backgrounds || {};
  const ids = Object.keys(lib);
  const list = h('div', { class: 'bg-lib' });
  for (const id of ids) {
    const b = lib[id];
    const sw = h('span', { class: 'bg-swatch' });
    paintSaved(sw, b);
    const used = doc.layouts.filter((l) => l['bg.type'] === 'library' && l['bg.library'] === id).length;
    list.append(h('div', { class: 'bg-item', title: `${b.name}: ${BG_KIND_LABEL[b.kind] || b.kind} from ${b.source || 'an imported file'} (${b.where || ''})` },
      sw,
      h('div', { class: 'bg-meta' }, h('div', { class: 'bg-name' }, b.name),
        h('div', { class: 'muted small' }, `${BG_KIND_LABEL[b.kind] || b.kind}${b.source ? ' · ' + b.source : ''}${used ? ` · ${used} layout${used > 1 ? 's' : ''}` : ''}${doc.masterBackground === id ? ' · master' : ''}`)),
      h('button', { type: 'button', class: 'icon', title: `Use on layout “${layout().name}”`, onclick: () => {
        const lay = layout(); lay['bg.type'] = 'library'; lay['bg.library'] = id; commit(); renderAll();
      } }, '⤵'),
      h('button', { type: 'button', class: 'icon', title: 'Remove from the design', onclick: () => removeBackground(id) }, '✕')));
  }
  if (!ids.length) list.append(h('div', { class: 'muted small' }, 'None yet. Import layouts from a PowerPoint file, or add a file’s backgrounds below.'));
  const libNodes = [
    h('div', { class: 'field wide' }, h('div', { class: 'hint' }, 'Backgrounds from imported PowerPoint files (gradients, patterns, pictures, theme styles), kept in the design file. ⤵ puts one on the current layout; or choose Layout ▸ Background ▸ Saved background.'), list),
    Object.assign(fieldControl({ key: 'masterBackground', label: 'Slide master background', type: 'select',
      options: [['', doc.base ? 'Keep the base template’s' : 'Default (white)'], ...backgroundOptions().slice(1)] },
      () => doc.masterBackground || '', (v) => { doc.masterBackground = v; commit(); renderAll(); }), { className: 'field wide' }),
    h('div', { class: 'row', style: { padding: '0 14px 10px' } },
      h('button', { type: 'button', title: 'Save the backgrounds of a .pptx/.potx in this design without importing its layouts', onclick: () => $('#fileBackgrounds').click() }, 'Add from a PowerPoint…')),
  ];
  ui.openGroups.bglib = ui.openGroups.bglib ?? true;
  panel.append(groupSection('bglib', `Saved backgrounds (${ids.length})`, libNodes));

  // output
  const out = doc.output;
  const outNodes = [
    fieldControl({ key: 'format', label: 'File type', type: 'select', options: [['pptx', 'Presentation (.pptx)'], ['potx', 'PowerPoint template (.potx)']] },
      () => out.format, (v) => { out.format = v; commit(); updateToolbar(); renderPanel(); }),
    fieldControl({ key: 'keepBuiltin', label: base ? 'Keep the base template’s existing layouts' : 'Also include PowerPoint’s 11 standard layouts', type: 'checkbox' },
      () => out.keepBuiltin, (v) => { out.keepBuiltin = v; commit(); }),
    fieldControl({ key: 'samples', label: 'Add a sample slide for each layout', type: 'checkbox' },
      () => out.samples, (v) => { out.samples = v; commit(); }),
  ];
  outNodes[0].classList.add('wide');
  panel.append(groupSection('out', 'Export', outNodes));
  panel.append(h('div', { class: 'panel-actions' },
    h('button', { class: 'primary', onclick: buildTemplate }, `Export .${out.format}`),
    h('button', { onclick: saveDesign }, 'Save design (.json)'),
    h('button', { onclick: saveDesignAs }, 'Save as…')));
  panel.append(h('div', { class: 'panel-note', html:
    'The exported file contains your layouts as real PowerPoint slide layouts. Save a <b>.potx</b> (or save the .pptx as a template from PowerPoint) to use it with <b>File ▸ New</b>. The design file (.json) keeps everything editable here, including images. You can also build it from the command line:<br><code>unideck-designer build design.json out.pptx</code>' }));
}

function baseLayoutNames(base) {
  const names = base.info.layoutNames || base.info.layouts || [];
  return names.map((n) => (typeof n === 'string' ? n : n.name));
}

function changeSlideSize(w, hh, preset) {
  w = Number(w); hh = Number(hh);
  if (!(w >= 1 && w <= 56 && hh >= 1 && hh <= 56)) { toast('Slide size must be between 1 and 56 inches.', true); renderPanel(); return; }
  const sx = w / doc.slide.width, sy = hh / doc.slide.height;
  if (Math.abs(sx - 1) > 1e-6 || Math.abs(sy - 1) > 1e-6) {
    const any = doc.layouts.some((l) => l.elements.length);
    if (any && confirm('Scale existing elements to the new slide size?\n\nOK = scale positions and sizes, Cancel = keep them as they are.')) {
      for (const l of doc.layouts) for (const e of l.elements) {
        e.x = round(e.x * sx); e.w = round(e.w * sx); e.y = round(e.y * sy); e.h = round(e.h * sy);
      }
    }
  }
  doc.slide = { preset, width: w, height: hh };
  commit();
  renderAll();
  zoomFit();
}

// ------------------------------------------------------------------------------------------
// server calls
// ------------------------------------------------------------------------------------------
function buildSpec() {
  const spec = clone({ name: doc.name, slide: doc.slide, output: doc.output, layouts: doc.layouts });
  // -- saved backgrounds in use, with their images --
  const usedBg = new Set(doc.layouts.filter((l) => ['library', 'source'].includes(l['bg.type'])).map((l) => l['bg.library']));
  if (doc.masterBackground) usedBg.add(doc.masterBackground);
  spec.backgrounds = {};
  spec.assets = {};
  spec.masterBackground = doc.masterBackground || '';
  for (const id of usedBg) {
    const b = (doc.backgrounds || {})[id];
    if (!b) continue;
    spec.backgrounds[id] = clone(b);
    for (const a of b.assets || []) if (doc.assets[a]) spec.assets[a] = doc.assets[a];
  }
  if (doc.base && doc.base.info) {
    spec.imported = doc.base.importedLayouts || [];
    spec.importedFile = doc.base.info.file;
  }
  for (const l of spec.layouts) {
    if (l['bg.image']) l['bg.image'] = assetUrl(l['bg.image']);
    for (const e of l.elements) {
      if (e.kind === 'picture') e['picture.src'] = assetUrl(e['picture.src']);
      for (const k of Object.keys(e)) if (k.startsWith('ui.')) delete e[k];
    }
  }
  return spec;
}

async function buildTemplate() {
  for (const l of doc.layouts) {
    const missing = l.elements.find((e) => e.kind === 'picture' && !e['picture.src']);
    if (missing) { toast(`“${missing.name}” on layout “${l.name}” has no image.`, true); return; }
    if (l['bg.type'] === 'picture' && !l['bg.image']) { toast(`Layout “${l.name}” has a picture background but no image.`, true); return; }
    if (l['bg.type'] === 'library' && !bgEntry(l['bg.library'])) { toast(`Layout “${l.name}” uses a saved background but none is chosen.`, true); return; }
  }
  const btn = $('#exportBtn');
  btn.disabled = true;
  $('#buildStatus').textContent = 'Building…';
  try {
    const res = await fetch('api/build', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ spec: buildSpec(), base: doc.base ? doc.assets[doc.base.asset] : null }),
    });
    if (!res.ok) {
      let msg = `${res.status} ${res.statusText}`;
      try { msg = (await res.json()).error || msg; } catch (e) { /* not json */ }
      throw new Error(msg);
    }
    const blob = await res.blob();
    const name = `${safeFileName(doc.name)}.${doc.output.format}`;
    download(blob, name);
    let warnings = [];
    try { warnings = JSON.parse(res.headers.get('X-Template-Warnings') || '[]'); } catch (e) { /* ignore */ }
    $('#buildStatus').textContent = `Exported ${name} · ${(blob.size / 1024).toFixed(0)} KB` + (warnings.length ? ` · ${warnings.length} note(s)` : '');
    $('#buildStatus').title = warnings.join('\n');
    if (warnings.length) toast(`Exported ${name}. ${warnings.join(' ')}`, true);
    else toast(`Exported ${name}`);
  } catch (e) {
    $('#buildStatus').textContent = 'Export failed';
    const offline = e instanceof TypeError;
    toast(offline ? 'Cannot reach the designer server. Is server.py still running?' : `Export failed: ${e.message}`, true);
  } finally {
    btn.disabled = false;
  }
}

async function loadBaseTemplate(file) {
  const dataUrl = await readFileAsDataURL(file);
  $('#buildStatus').textContent = 'Reading template…';
  try {
    const info = await importRequest(dataUrl);
    const firstBase = !doc.base;
    setBase(file.name, dataUrl, info, []);
    if (firstBase) doc.output.keepBuiltin = true; // add to the base's layouts rather than replace them
    $('#buildStatus').textContent = '';
    if (Math.abs(info.width - doc.slide.width) > 0.01 || Math.abs(info.height - doc.slide.height) > 0.01) {
      changeSlideSize(info.width, info.height, SCHEMA.slideSizes.find((s) => Math.abs((s[2] || 0) - info.width) < 0.01 && Math.abs((s[3] || 0) - info.height) < 0.01)?.[0] || 'custom');
    } else {
      commit();
      renderAll();
    }
    toast(`Using ${file.name} as the base template`);
  } catch (e) {
    $('#buildStatus').textContent = '';
    toast(`Could not read that file: ${e.message}`, true);
  }
}

// ------------------------------------------------------------------------------------------
// importing layouts from an existing PowerPoint file
// ------------------------------------------------------------------------------------------
async function importRequest(dataUrl) {
  const res = await fetch('api/import', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ file: dataUrl }) });
  const info = await res.json();
  if (!res.ok) throw new Error(info.error || res.statusText);
  return info;
}

function setBase(name, dataUrl, info, importedLayouts) {
  Object.assign(doc.assets, info.assets || {}); // master graphics and imported pictures
  const { layouts, assets, backgrounds, ...rest } = info;
  mergeBackgrounds(info, name);
  rest.layoutNames = (layouts || []).map((l) => l.name);
  rest.layoutsUsed = Object.fromEntries((layouts || []).filter((l) => l.src && l.usedBySlides).map((l) => [l.src.part, l.usedBySlides]));
  doc.base = { name, asset: addAsset(dataUrl), info: rest, importedLayouts };
}

function presetForSize(w, hh) {
  return SCHEMA.slideSizes.find((s) => Math.abs((s[2] || 0) - w) < 0.01 && Math.abs((s[3] || 0) - hh) < 0.01)?.[0] || 'custom';
}

function layoutFromImport(src) {
  const lay = { ...clone(src), id: uid('L') };
  delete lay.usedBySlides;
  for (const f of SCHEMA.layoutFields) if (!(f.key in lay)) lay[f.key] = clone(f.default);
  lay.elements = lay.elements.map((e) => ({ ...e, id: uid() }));
  return lay;
}

async function openImport(file) {
  $('#buildStatus').textContent = `Reading ${file.name}…`;
  let dataUrl, info;
  try {
    dataUrl = await readFileAsDataURL(file);
    info = await importRequest(dataUrl);
  } catch (e) {
    toast(`Could not read ${file.name}: ${e.message}`, true);
    return;
  } finally {
    $('#buildStatus').textContent = '';
  }
  if (!info.layouts.length) { toast(`${file.name} has no slide layouts to import.`, true); return; }
  Object.assign(doc.assets, info.assets); // so thumbnails can show pictures
  showImportDialog(file.name, dataUrl, info);
}

function showImportDialog(fileName, dataUrl, info) {
  const sameBase = doc.base && doc.base.info && doc.base.info.file === info.file;
  const chosen = new Set(info.layouts.map((_, i) => i));
  const backdrop = h('div', { class: 'modal-backdrop' });
  const close = () => { backdrop.remove(); document.removeEventListener('keydown', onKey, true); };
  const onKey = (e) => { if (e.key === 'Escape' && isTopModal(backdrop)) { e.stopPropagation(); close(); } };
  document.addEventListener('keydown', onKey, true);

  const count = h('span', { class: 'muted small' });
  const importBtn = h('button', { class: 'primary' });
  const refresh = () => {
    count.textContent = `${chosen.size} of ${info.layouts.length} selected`;
    importBtn.textContent = `Import ${chosen.size} layout${chosen.size === 1 ? '' : 's'}`;
    importBtn.disabled = !chosen.size;
    $$('.import-card', backdrop).forEach((c) => {
      const on = chosen.has(Number(c.dataset.i));
      c.classList.toggle('on', on);
      $('input', c).checked = on;
    });
  };

  const body = h('div', { class: 'modal-body' });
  body.append(h('div', { class: 'muted', html:
    'Pick the layouts to build your template from. Each one opens as an editable layout. Anything the designer can’t reformat, such as groups, tables, freeforms and gradient fills, is <b>kept exactly as it is</b> in the file. You can still move, resize or delete it.' }));
  body.append(h('div', { class: 'import-tools' },
    h('button', { class: 'small', onclick: () => { info.layouts.forEach((_, i) => chosen.add(i)); refresh(); } }, 'Select all'),
    h('button', { class: 'small', onclick: () => { chosen.clear(); refresh(); } }, 'Select none'), count));

  const ppi = 158 / Math.max(info.width, info.height * 1.4);
  let lastMaster = -1, grid = null;
  info.layouts.forEach((lay, i) => {
    if (lay.master !== lastMaster) {
      lastMaster = lay.master;
      if (info.masters.length > 1) body.append(h('div', { class: 'master-head' }, `Slide master ${lay.master + 1}`));
      grid = h('div', { class: 'import-grid' });
      body.append(grid);
    }
    const thumb = h('div', { class: 'thumb' });
    renderSlideInto(thumb, lay, ppi, false, info);
    const kept = lay.elements.filter((e) => e.kind === 'preserved').length;
    const phs = lay.elements.filter((e) => e.kind === 'placeholder').length;
    const bits = [`${phs} placeholder${phs === 1 ? '' : 's'}`];
    if (lay.elements.length - phs) bits.push(`${lay.elements.length - phs} other`);
    if (kept) bits.push(`${kept} kept as-is`);
    if (lay.usedBySlides) bits.push(`used by ${lay.usedBySlides} slide${lay.usedBySlides === 1 ? '' : 's'}`);
    const card = h('label', { class: 'import-card', 'data-i': i },
      h('input', { type: 'checkbox' }), thumb, h('div', { class: 'cap' }, lay.name, h('small', {}, bits.join(' · '))));
    $('input', card).addEventListener('change', (e) => { if (e.target.checked) chosen.add(i); else chosen.delete(i); refresh(); });
    grid.append(card);
  });

  const hasDesign = doc.layouts.some((l) => l.elements.length);
  const modeNew = h('input', { type: 'radio', name: 'impmode', value: 'new', checked: true });
  const modeAdd = h('input', { type: 'radio', name: 'impmode', value: 'add' });
  const keepOthers = h('input', { type: 'checkbox' });
  // "add" keeps the design's current choice unless the user changes it; "new" starts unticked
  modeAdd.addEventListener('change', () => { keepOthers.checked = !!doc.output.keepBuiltin; });
  modeNew.addEventListener('change', () => { keepOthers.checked = false; });
  body.append(h('div', { class: 'import-options' },
    h('label', {}, modeNew, h('span', {}, h('b', {}, 'Start a new template from this file'),
      h('div', { class: 'hint' }, 'Uses the file’s slide master, theme, fonts and slide size. The selected layouts are edited in place, so everything you don’t change stays exactly as it was.'))),
    h('label', {}, modeAdd, h('span', {}, h('b', {}, 'Add to the current design'),
      h('div', { class: 'hint' }, sameBase ? 'The current design already uses this file as its base.'
        : doc.base ? 'The current design uses a different base file, so these layouts will be rebuilt from their settings and kept-as-is elements are left out.'
          : 'This file becomes the base template of the current design.'))),
    h('label', {}, keepOthers, h('span', {}, 'Keep the file’s other (unselected) layouts in the exported template')),
    info.slides ? h('div', { class: 'hint', style: { marginLeft: 0 } }, `The file’s ${info.slides} slide(s) are kept in the export. Layouts those slides use are kept as well.`) : null));

  importBtn.addEventListener('click', async () => {
    const picked = info.layouts.filter((_, i) => chosen.has(i));
    const mode = modeAdd.checked ? 'add' : 'new';
    if (mode === 'new' && hasDesign && !(await confirmDiscard('Replace the current design with layouts from this file?'))) return;
    close();
    applyImport(fileName, dataUrl, info, picked, mode, keepOthers.checked);
  });

  backdrop.append(h('div', { class: 'modal', role: 'dialog', 'aria-label': 'Import layouts' },
    h('div', { class: 'modal-head' }, h('h2', {}, `Import layouts from “${fileName}”`), h('button', { class: 'icon', title: 'Close', onclick: close }, '✕')),
    body,
    h('div', { class: 'modal-foot' }, h('span', { class: 'grow muted small' }, `${info.width} × ${info.height} in · ${info.masters.length} master${info.masters.length > 1 ? 's' : ''}`),
      h('button', { onclick: close }, 'Cancel'), importBtn)));
  backdrop.addEventListener('pointerdown', (e) => { if (e.target === backdrop) close(); });
  document.body.append(backdrop);
  refresh();
}

function applyImport(fileName, dataUrl, info, picked, mode, keepOthers) {
  const layouts = picked.map(layoutFromImport);
  const parts = picked.map((l) => l.src.part);
  if (mode === 'new') {
    const assets = doc.assets;
    const backgrounds = doc.backgrounds || {};
    doc = newDocShell();
    doc.assets = assets;
    doc.backgrounds = backgrounds; // saved backgrounds stay available
    doc.name = fileName.replace(/\.(pptx|potx)$/i, '') + ' (new template)';
    doc.slide = { preset: presetForSize(info.width, info.height), width: info.width, height: info.height };
    doc.output = { format: 'pptx', keepBuiltin: keepOthers, samples: false };
    setBase(fileName, dataUrl, info, parts);
    doc.layouts = layouts;
    ui.layoutIdx = 0;
  } else {
    const sameBase = doc.base && doc.base.info && doc.base.info.file === info.file;
    if (!doc.base) {
      setBase(fileName, dataUrl, info, parts);
      if (Math.abs(info.width - doc.slide.width) > 0.01 || Math.abs(info.height - doc.slide.height) > 0.01) {
        doc.slide = { preset: presetForSize(info.width, info.height), width: info.width, height: info.height };
      }
    } else if (sameBase) {
      doc.base.importedLayouts = Array.from(new Set([...(doc.base.importedLayouts || []), ...parts]));
    } else {
      // different base: these become ordinary layouts rebuilt from their fields
      for (const l of layouts) {
        delete l.src;
        l.master = 0;
        l.elements = l.elements.filter((e) => e.kind !== 'preserved').map((e) => { const c = { ...e }; delete c.src; return c; });
      }
    }
    mergeBackgrounds(info, fileName);
    doc.output.keepBuiltin = keepOthers;
    ui.layoutIdx = doc.layouts.length;
    doc.layouts.push(...layouts);
  }
  ui.sel = [];
  if (mode === 'new') { resetHistory(); setFile(null, null, false); } else commit();
  renderAll();
  zoomFit();
  autosave();
  toast(`Imported ${layouts.length} layout${layouts.length === 1 ? '' : 's'} from ${fileName}`);
}

// ------------------------------------------------------------------------------------------
// saving & opening design files
// ------------------------------------------------------------------------------------------
// Where browsers offer the File System Access API (Chrome, Edge), Save writes back to the file that was
// opened or last saved, and Save as asks where to put it. Elsewhere (Firefox, Safari) a save is a
// download: Save as asks for the file name, and the browser picks the folder.
const CAN_PICK = typeof window.showSaveFilePicker === 'function' && typeof window.showOpenFilePicker === 'function';
const DESIGN_TYPES = [{ description: 'Template design', accept: { 'application/json': ['.json'] } }];
const OPEN_TYPES = [{ description: 'Designs and PowerPoint files', accept: {
  'application/json': ['.json'],
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'],
  'application/vnd.openxmlformats-officedocument.presentationml.template': ['.potx'] } }];
// name: the design's file name, or null before it's first saved; handle: where Save writes (picker
// browsers only); savedHash: hashDoc() as last saved or opened, or null if it never was
const file = { name: null, handle: null, savedHash: null };

function docState() {
  const { assets, ...rest } = doc; // assets only change along with the elements that use them
  return JSON.stringify(rest);
}
function hashDoc() {
  const str = docState();
  let h1 = 0x811c9dc5, h2 = str.length; // two 32-bit FNV-style hashes, so a collision is far-fetched
  for (let i = 0; i < str.length; i++) {
    const c = str.charCodeAt(i);
    h1 = Math.imul(h1 ^ c, 16777619);
    h2 = Math.imul(h2 ^ c, 2246822519) + i;
  }
  return (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
}
function isDirty() { return file.savedHash !== hashDoc(); }

function setFile(name, handle, saved) {
  file.name = name;
  file.handle = handle || null;
  file.savedHash = saved ? hashDoc() : null;
  autosave();
  updateFileState();
}

function updateFileState() {
  if (!doc) return;
  const dirty = isDirty();
  const label = file.name || doc.name;
  document.title = `${dirty ? '• ' : ''}${label} · Template Designer`;
  const el = $('#fileState');
  if (!el) return;
  el.classList.toggle('dirty', dirty);
  const how = !file.name ? 'Save (Ctrl+S) to keep a copy you can open again.'
    : CAN_PICK && file.handle ? `Save (Ctrl+S) writes to ${file.name}.`
    : CAN_PICK ? 'Save (Ctrl+S) asks where to save it.' : `Save (Ctrl+S) downloads ${file.name} again.`;
  if (!file.name) {
    el.textContent = dirty ? '● Not saved' : '';
    el.title = dirty ? `This design hasn’t been saved to a file. ${how}` : '';
  } else {
    el.textContent = `${dirty ? '●' : '✓'} ${file.name}`;
    el.title = `${dirty ? `Unsaved changes to ${file.name}` : `All changes saved to ${file.name}`}. ${dirty ? how : ''}`.trim();
  }
}

// -- fields commit on "change", which a shortcut doesn't fire: finish the edit first
function finishEditing() {
  const a = document.activeElement;
  if (a && a !== document.body && typeof a.blur === 'function') a.blur();
}

function designFileName(s) {
  let n = safeFileName(String(s || '').trim());
  if (/\.json$/i.test(n)) return n;
  if (/\.design$/i.test(n)) return n + '.json';
  return n + '.design.json';
}
function designBlob() {
  return new Blob([JSON.stringify(exportDesign(), null, 1)], { type: 'application/json' });
}
async function writeTo(handle, blob) {
  const w = await handle.createWritable();
  await w.write(blob);
  await w.close();
}

// Save to the design's file; returns whether it was saved
async function saveDesign() {
  finishEditing();
  if (file.handle) {
    const blob = designBlob();
    try {
      await writeTo(file.handle, blob);
      setFile(file.handle.name, file.handle, true);
      toast(`Saved ${file.name}`);
      return true;
    } catch (e) {
      if (e.name === 'AbortError') return false;
      toast(`Could not write ${file.handle.name} (${e.message}). Choose where to save it.`, true);
      return saveDesignAs();
    }
  }
  if (!CAN_PICK && file.name) {
    download(designBlob(), file.name);
    setFile(file.name, null, true);
    toast(`Saved ${file.name} to your downloads folder`);
    return true;
  }
  return saveDesignAs();
}

// Save under a new name (and, where the browser allows, place); returns whether it was saved
async function saveDesignAs() {
  finishEditing();
  const suggested = designFileName(file.name || doc.name);
  if (CAN_PICK) {
    const blob = designBlob();
    let handle;
    try {
      handle = await window.showSaveFilePicker({ suggestedName: suggested, types: DESIGN_TYPES });
    } catch (e) {
      if (e.name !== 'AbortError') toast(`Could not save: ${e.message}`, true);
      return false;
    }
    try {
      await writeTo(handle, blob);
    } catch (e) {
      toast(`Could not write ${handle.name}: ${e.message}`, true);
      return false;
    }
    setFile(handle.name, handle, true);
    toast(`Saved ${file.name}`);
    return true;
  }
  const name = await askText('Save as', 'File name (your browser saves it in its downloads folder):', suggested, 'Save');
  if (name === null) return false;
  const fname = designFileName(name);
  download(designBlob(), fname);
  setFile(fname, null, true);
  toast(`Saved ${fname} to your downloads folder`);
  return true;
}

// Before replacing the design: true to go ahead (after saving it, if asked), false to cancel
async function confirmDiscard(action) {
  if (!isDirty()) return true;
  const label = file.name ? `“${file.name}”` : 'this design';
  const answer = await askChoice('Save changes?', `${action} You have unsaved changes to ${label}.`,
    [['cancel', 'Cancel'], ['discard', 'Don’t save'], ['save', 'Save', 'primary']]);
  if (answer === 'save') return saveDesign();
  return answer === 'discard';
}

async function openFile() {
  if (!CAN_PICK) { $('#fileOpen').value = ''; $('#fileOpen').click(); return; }
  let handle;
  try {
    [handle] = await window.showOpenFilePicker({ types: OPEN_TYPES });
  } catch (e) {
    if (e.name !== 'AbortError') toast(`Could not open: ${e.message}`, true);
    return;
  }
  openChosenFile(await handle.getFile(), handle);
}

// A design opens in place of this one; a PowerPoint file opens the import dialog
async function openChosenFile(f, handle = null) {
  try {
    if (/\.(pptx|potx)$/i.test(f.name)) { await openImport(f); return; }
    const d = JSON.parse(await f.text());
    if (!d || d.app !== APP_ID || !Array.isArray(d.layouts)) throw new Error('Not a Template Designer design file.');
    if (!(await confirmDiscard(`Open ${f.name}?`))) return;
    loadDesign(d);
    setFile(f.name, handle, true);
    autosave();
    toast(`Opened ${f.name}`);
  } catch (err) {
    toast(`Could not open ${f.name}: ${err.message}`, true);
  }
}

// ------------------------------------------------------------------------------------------
// small dialogs
// ------------------------------------------------------------------------------------------
function openModal(title, body, foot, { narrow = true, onClose } = {}) {
  const backdrop = h('div', { class: 'modal-backdrop' });
  const close = () => {
    backdrop.remove();
    document.removeEventListener('keydown', onKey, true);
    if (onClose) onClose();
  };
  const onKey = (e) => { if (e.key === 'Escape' && isTopModal(backdrop)) { e.stopPropagation(); e.preventDefault(); close(); } };
  document.addEventListener('keydown', onKey, true);
  backdrop.append(h('div', { class: 'modal' + (narrow ? ' narrow' : ''), role: 'dialog', 'aria-label': title },
    h('div', { class: 'modal-head' }, h('h2', {}, title), h('button', { class: 'icon', title: 'Close', onclick: close }, '✕')),
    h('div', { class: 'modal-body' }, body),
    foot ? h('div', { class: 'modal-foot' }, foot) : null));
  backdrop.addEventListener('pointerdown', (e) => { if (e.target === backdrop) close(); });
  document.body.append(backdrop);
  return close;
}

function isTopModal(backdrop) { return $$('.modal-backdrop').pop() === backdrop; }

// Resolves with the key of the button pressed, or 'cancel'
function askChoice(title, message, buttons) {
  return new Promise((resolve) => {
    let answer = 'cancel';
    const close = openModal(title, h('p', {}, message), buttons.map(([key, label, cls]) =>
      h('button', { class: cls || '', 'data-key': key, onclick: () => { answer = key; close(); } }, label)),
    { onClose: () => resolve(answer) });
    const def = $$('.modal-backdrop .modal-foot button').pop();
    if (def) def.focus();
  });
}

// Resolves with the text entered, or null
function askText(title, message, value, okLabel = 'OK') {
  return new Promise((resolve) => {
    let answer = null;
    const input = h('input', { type: 'text', value, style: { width: '100%' }, spellcheck: 'false' });
    const ok = () => { if (input.value.trim()) { answer = input.value.trim(); close(); } };
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); ok(); } });
    const close = openModal(title, [h('p', {}, message), input],
      [h('button', { onclick: () => close() }, 'Cancel'), h('button', { class: 'primary', onclick: ok }, okLabel)],
      { onClose: () => resolve(answer) });
    input.focus();
    const dot = value.toLowerCase().indexOf('.design.json');
    input.setSelectionRange(0, dot > 0 ? dot : value.length);
  });
}

const MOD = /Mac|iPhone|iPad/.test(navigator.platform) ? '⌘' : 'Ctrl';
function showShortcuts() {
  const keys = (...ks) => h('span', { class: 'keys' }, ks.flatMap((k, i) => [i ? ' ' : '', h('kbd', {}, k)]));
  const row = (ks, what) => [keys(...ks), h('span', {}, what)];
  const list = h('div', { class: 'shortcut-list' },
    h('h4', {}, 'File'),
    ...row([MOD, 'S'], 'Save'), ...row([MOD, 'Shift', 'S'], 'Save as…'), ...row([MOD, 'O'], 'Open a design or PowerPoint file'),
    ...row([MOD, 'E'], 'Export the template'),
    h('h4', {}, 'Edit'),
    ...row([MOD, 'Z'], 'Undo'), ...row([MOD, 'Shift', 'Z'], 'Redo (also ' + MOD + '+Y)'),
    ...row([MOD, 'C'], 'Copy'), ...row([MOD, 'V'], 'Paste (an image too)'), ...row([MOD, 'D'], 'Duplicate'),
    ...row([MOD, 'A'], 'Select everything on the layout'), ...row(['Del'], 'Delete the selection'),
    ...row(['←', '↑', '→', '↓'], 'Nudge (by the grid when snapping to a visible grid)'), ...row(['Shift', 'arrow'], 'Nudge by 0.1 in'),
    ...row(['Esc'], 'Clear the selection'),
    h('h4', {}, 'View'),
    ...row([MOD, '+'], 'Zoom in'), ...row([MOD, '−'], 'Zoom out'), ...row([MOD, '0'], 'Fit the slide to the window'),
    ...row([MOD, 'wheel'], 'Zoom'), ...row(['?'], 'This list'));
  openModal('Keyboard shortcuts', [list, h('p', { class: 'muted small' }, 'Drop a design (.json) or a PowerPoint file on the window to open it, or an image on the slide to add it.')]);
}

// ------------------------------------------------------------------------------------------
// top-level render & commands
// ------------------------------------------------------------------------------------------
function renderAll() {
  $('#docName').value = doc.name;
  renderLayoutList();
  renderLayers();
  renderStage();
  renderPanel();
  updateToolbar();
}

function updateToolbar() {
  const n = ui.sel.length;
  $('[data-cmd=undo]').disabled = hist.idx <= 0;
  $('[data-cmd=redo]').disabled = hist.idx >= hist.stack.length - 1;
  $$('#arrangeBar button').forEach((b) => (b.disabled = !n));
  $$('[data-cmd=distH],[data-cmd=distV]').forEach((b) => (b.disabled = n < 3));
  $('#alignHint').textContent = n === 1 ? 'aligns to slide' : n > 1 ? 'aligns to selection' : '';
  $('#exportBtn').textContent = `Export .${doc.output.format}`;
}

function zoomFit() { ui.zoom = 1; renderStage(); }
function zoomBy(f) { ui.zoom = clamp(ui.zoom * f, 0.2, 8); renderStage(); }

const COMMANDS = {
  new: async () => {
    if (!(await confirmDiscard('Start a new template?'))) return;
    newDoc(); ui.layoutIdx = 0; ui.sel = []; resetHistory(); renderAll(); zoomFit(); autosave();
    setFile(null, null, true);
  },
  open: openFile,
  save: saveDesign,
  saveAs: saveDesignAs,
  shortcuts: showShortcuts,
  undo, redo,
  zoomIn: () => zoomBy(1.2), zoomOut: () => zoomBy(1 / 1.2), zoomFit,
  build: buildTemplate,
  alignLeft: () => align('alignLeft'), alignCenter: () => align('alignCenter'), alignRight: () => align('alignRight'),
  alignTop: () => align('alignTop'), alignMiddle: () => align('alignMiddle'), alignBottom: () => align('alignBottom'),
  distH: () => align('distH'), distV: () => align('distV'),
  toFront: () => zorder('toFront'), forward: () => zorder('forward'), backward: () => zorder('backward'), toBack: () => zorder('toBack'),
  duplicate: () => duplicateSelected(), delete: deleteSelected,
};

function updateFormatGeometryFields() {
  if (ui.tab !== 'format') return;
  const sel = selected();
  if (sel.length !== 1) return;
  for (const k of ['x', 'y', 'w', 'h']) {
    const inp = $(`#panel input[data-key="${k}"]`);
    if (inp && document.activeElement !== inp) inp.value = sel[0][k];
  }
  $('#statusLeft').textContent = statusSelection().trim();
}

function onKeyDown(ev) {
  const tag = (ev.target.tagName || '').toLowerCase();
  const typing = tag === 'input' || tag === 'textarea' || tag === 'select' || ev.target.isContentEditable;
  const mod = ev.ctrlKey || ev.metaKey;
  if ($('.modal-backdrop')) return; // a dialog is open
  const key = ev.key.toLowerCase();
  if (mod && key === 's') { ev.preventDefault(); if (ev.shiftKey) saveDesignAs(); else saveDesign(); return; }
  if (mod && key === 'o') { ev.preventDefault(); openFile(); return; }
  if (mod && key === 'e') { ev.preventDefault(); finishEditing(); buildTemplate(); return; }
  if (typing) return;
  if (mod && (ev.key === '=' || ev.key === '+')) { ev.preventDefault(); zoomBy(1.2); return; }
  if (mod && ev.key === '-') { ev.preventDefault(); zoomBy(1 / 1.2); return; }
  if (mod && ev.key === '0') { ev.preventDefault(); zoomFit(); return; }
  if (ev.key === '?' && !mod) { ev.preventDefault(); showShortcuts(); return; }
  if (mod && ev.key.toLowerCase() === 'z') { ev.preventDefault(); if (ev.shiftKey) redo(); else undo(); return; }
  if (mod && ev.key.toLowerCase() === 'y') { ev.preventDefault(); redo(); return; }
  if (mod && ev.key.toLowerCase() === 'd') { ev.preventDefault(); duplicateSelected(); return; }
  if (mod && ev.key.toLowerCase() === 'c') { copySelected(); return; }
  if (mod && ev.key.toLowerCase() === 'v') { if (ui.clipboard) { ev.preventDefault(); paste(); } return; }
  if (mod && ev.key.toLowerCase() === 'a') { ev.preventDefault(); ui.sel = layout().elements.map((e) => e.id); renderSelectionChange(); return; }
  if (ev.key === 'Delete' || ev.key === 'Backspace') { if (ui.sel.length) { ev.preventDefault(); deleteSelected(); } return; }
  if (ev.key === 'Escape') { ui.sel = []; closeMenus(); renderSelectionChange(); return; }
  const step = ev.shiftKey ? 0.1 : ui.grid.snap && ui.grid.show ? ui.grid.size : 0.01;
  const arrows = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] };
  if (arrows[ev.key] && ui.sel.length) { ev.preventDefault(); nudge(...arrows[ev.key]); }
}

function bindEvents() {
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-cmd]');
    if (b && COMMANDS[b.dataset.cmd]) COMMANDS[b.dataset.cmd]();
    if (!e.target.closest('.menu-wrap')) closeMenus();
  });
  $('#tabs').addEventListener('click', (e) => {
    const b = e.target.closest('[data-tab]');
    if (!b) return;
    ui.tab = b.dataset.tab;
    renderPanel();
  });
  $('#docName').addEventListener('change', (e) => { doc.name = e.target.value.trim() || 'My Template'; commit(); if (ui.tab === 'template') renderPanel(); });

  // layout presets menu
  const menu = $('#layoutPresetMenu');
  menu.append(h('div', { class: 'menu-title' }, 'New layout from'));
  for (const name of Object.keys(LAYOUT_PRESETS)) menu.append(h('button', { onclick: () => { menu.hidden = true; addLayout(name); } }, name));
  menu.append(h('div', { class: 'menu-title' }, 'Or'));
  menu.append(h('button', { onclick: () => { menu.hidden = true; duplicateLayout(); } }, 'Duplicate current layout'));
  menu.append(h('button', { onclick: () => { menu.hidden = true; $('#fileOpen').value = ''; $('#fileOpen').click(); } }, 'Import from PowerPoint…'));
  $('#addLayoutBtn').addEventListener('click', (e) => { e.stopPropagation(); closeMenus(menu); menu.hidden = !menu.hidden; });

  // grid
  $('#gridShow').checked = ui.grid.show;
  $('#gridSnap').checked = ui.grid.snap;
  $('#gridSize').value = String(ui.grid.size);
  $('#gridShow').addEventListener('change', (e) => { ui.grid.show = e.target.checked; renderStage(); });
  $('#gridSnap').addEventListener('change', (e) => { ui.grid.snap = e.target.checked; });
  $('#gridSize').addEventListener('change', (e) => { ui.grid.size = Number(e.target.value); renderStage(); });

  // stage
  const slide = $('#slide');
  slide.addEventListener('pointerdown', onStagePointerDown);
  slide.addEventListener('pointermove', onStagePointerMove);
  slide.addEventListener('pointerup', onStagePointerUp);
  slide.addEventListener('pointercancel', onStagePointerUp);
  slide.addEventListener('dblclick', (e) => {
    const div = e.target.closest('.el');
    if (!div) return;
    ui.sel = [div.dataset.id];
    ui.tab = 'format';
    ui.openGroups.text = ui.openGroups.placeholder = true;
    renderSelectionChange();
    renderPanel();
    const ta = $('#panel details[data-group="text"] textarea, #panel details[data-group="placeholder"] textarea');
    if (ta) { ta.focus(); ta.select(); }
  });
  $('#stageWrap').addEventListener('pointerdown', (e) => {
    if (e.target === $('#stageWrap')) { ui.sel = []; renderSelectionChange(); }
  });
  $('#stageWrap').addEventListener('wheel', (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    e.preventDefault();
    zoomBy(e.deltaY < 0 ? 1.1 : 1 / 1.1);
  }, { passive: false });
  $('#stageWrap').addEventListener('dragover', (e) => { if (e.dataTransfer.types.includes('Files')) e.preventDefault(); });
  $('#stageWrap').addEventListener('drop', (e) => {
    const file = Array.from(e.dataTransfer.files || []).find((f) => f.type.startsWith('image/'));
    if (!file) return;
    e.preventDefault();
    insertPictureFromFile(file, slidePoint(e));
  });
  document.addEventListener('paste', (e) => {
    const tag = (e.target.tagName || '').toLowerCase();
    if (tag === 'input' || tag === 'textarea') return;
    const item = Array.from(e.clipboardData?.items || []).find((i) => i.type.startsWith('image/'));
    if (item) { e.preventDefault(); insertPictureFromFile(item.getAsFile()); }
  });
  window.addEventListener('resize', debounce(() => renderStage(), 100));
  document.addEventListener('keydown', onKeyDown);

  // files
  $('#filePicture').addEventListener('change', (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) insertPictureFromFile(f); });
  $('#fileImageField').addEventListener('change', async (e) => {
    const f = e.target.files[0];
    if (!f || !imagePickCb) return;
    const cb = imagePickCb;
    imagePickCb = null;
    cb(await readFileAsDataURL(f));
  });
  $('#fileBase').addEventListener('change', (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) loadBaseTemplate(f); });
  $('#fileBackgrounds').addEventListener('change', async (e) => {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    $('#buildStatus').textContent = `Reading ${f.name}…`;
    try {
      const n = mergeBackgrounds(await importRequest(await readFileAsDataURL(f)), f.name);
      commit();
      renderAll();
      toast(n ? `Saved ${n} background${n === 1 ? '' : 's'} from ${f.name}` : `No new backgrounds in ${f.name}`);
    } catch (err) {
      toast(`Could not read ${f.name}: ${err.message}`, true);
    } finally {
      $('#buildStatus').textContent = '';
    }
  });
  $('#fileOpen').addEventListener('change', (e) => {
    const f = e.target.files[0];
    e.target.value = '';
    if (f) openChosenFile(f);
  });
  // -- a design or PowerPoint file dropped anywhere opens it; any other drop off the slide is
  // -- swallowed, so the browser doesn't navigate away to the file
  let dragDepth = 0;
  const hasFiles = (e) => Array.from(e.dataTransfer?.types || []).includes('Files');
  document.addEventListener('dragenter', (e) => { if (hasFiles(e)) { dragDepth++; document.body.classList.add('drop-target'); } });
  document.addEventListener('dragleave', (e) => { if (hasFiles(e) && --dragDepth <= 0) { dragDepth = 0; document.body.classList.remove('drop-target'); } });
  document.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
  document.addEventListener('drop', (e) => {
    dragDepth = 0;
    document.body.classList.remove('drop-target');
    if (!hasFiles(e)) return;
    const wasHandled = e.defaultPrevented; // an image dropped on the slide
    e.preventDefault();
    if (wasHandled) return;
    const f = Array.from(e.dataTransfer.files || []).find((x) => /\.(json|pptx|potx)$/i.test(x.name));
    if (f) openChosenFile(f);
    else if (Array.from(e.dataTransfer.files || []).some((x) => x.type.startsWith('image/'))) toast('Drop images on the slide to add them.');
  });
  window.addEventListener('beforeunload', () => {
    try { storeSession(); } catch (e) { /* too large */ }
  });
}

function addFontList() {
  const fonts = ['Aptos', 'Aptos Display', 'Arial', 'Arial Black', 'Calibri', 'Calibri Light', 'Cambria', 'Candara', 'Century Gothic',
    'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Franklin Gothic Medium', 'Garamond', 'Georgia', 'Gill Sans MT', 'Helvetica',
    'Impact', 'Lato', 'Montserrat', 'Open Sans', 'Palatino Linotype', 'Roboto', 'Segoe UI', 'Segoe UI Light', 'Source Sans Pro',
    'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
  document.body.append(h('datalist', { id: 'fontList' }, fonts.map((f) => h('option', { value: f }))));
}

async function init() {
  try {
    SCHEMA = await (await fetch('static/schema.json', { cache: 'no-store' })).json();
  } catch (e) {
    document.body.innerHTML = '<p style="padding:2em;font:16px system-ui">Could not load the designer. Start it with <code>unideck-designer</code> (or <code>python -m unideck.designer</code>) and open the address it prints.</p>';
    return;
  }
  for (const f of SCHEMA.fields) FIELD[f.key] = f;
  addFontList();
  let restored = false;
  try {
    const saved = localStorage.getItem(AUTOSAVE_KEY);
    if (saved) {
      doc = newDocShell();
      loadDesign(JSON.parse(saved));
      restored = true;
    }
  } catch (e) { console.warn('autosave restore failed', e); }
  if (!restored) { newDoc(); resetHistory(); }
  let meta = null;
  try { meta = restored ? JSON.parse(localStorage.getItem(FILE_KEY) || 'null') : null; } catch (e) { /* ignore */ }
  file.name = (meta && meta.name) || null;
  file.savedHash = !restored || (meta && meta.dirty === false) ? hashDoc() : null;
  bindEvents();
  renderPalette();
  renderAll();
  updateFileState();
  requestAnimationFrame(zoomFit);
  if (restored) toast('Restored your last session');
}

// handle for the browser console / automated UI tests
window.designer = {
  get doc() { return doc; }, ui, layout: () => layout(), selected: () => selected(),
  commit, undo, redo, newDoc, resetHistory, renderAll, zoomFit, buildSpec,
  file, isDirty, saveDesign, saveDesignAs, openChosenFile, showShortcuts,
};

document.addEventListener('DOMContentLoaded', init);
