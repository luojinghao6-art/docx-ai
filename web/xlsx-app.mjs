// web/xlsx-app.mjs — /xlsx 页面入口：工具栏、公式栏、加载与保存。
// 网格本身的绘制/交互全在 xlsx-view.mjs；这里只管 DOM 和 HTTP。

import {
  XlsxView,
  createDemoWorkbook,
  normalizeSheets,
  recalcSheet,
  formatCellText,
} from './xlsx-view.mjs';

const $ = (id) => document.getElementById(id);
const els = {
  canvas: $('grid'),
  stage: $('stage'),
  tabs: $('tabs'),
  formula: $('formulaInput'),
  cellRef: $('cellRef'),
  save: $('saveBtn'),
  selInfo: $('selInfo'),
  status: $('status'),
  loading: $('loading'),
  title: $('docTitle'),
  banner: $('demoBanner'),
  loadError: $('loadError'),
  loadErrorText: $('loadErrorText'),
  retry: $('retryLoad'),
  demo: $('demoLoad'),
  open: $('openBtn'),
  download: $('downloadBtn'),
  openInput: $('openInput'),
  sr: $('xlsxSr'),
  fmtBold: $('fmtBold'),
  fmtItalic: $('fmtItalic'),
  fmtAlignLeft: $('fmtAlignLeft'),
  fmtAlignCenter: $('fmtAlignCenter'),
  fmtAlignRight: $('fmtAlignRight'),
  fmtBorderOuter: $('fmtBorderOuter'),
  fmtBorderAll: $('fmtBorderAll'),
  fmtFill: $('fmtFill'),
  fmtFillClear: $('fmtFillClear'),
  fmtFontColor: $('fmtFontColor'),
  fmtFontClear: $('fmtFontClear'),
  fmtNum: $('fmtNum'),
  insertRow: $('insertRowBtn'),
  insertCol: $('insertColBtn'),
  viewBtn: $('viewBtn'),
  viewMenu: $('viewMenu'),
  freezeRow: $('freezeRowBtn'),
  freezeCol: $('freezeColBtn'),
  freezeNone: $('freezeNoneBtn'),
  ctxMenu: $('xlsxCtxMenu'),
};

const state = {
  wb: null,
  sheets: {},
  activeId: null,
  dirty: false,
  source: '',
  readOnly: false,
  fileName: '',
  serverRev: 0,     // 多标签并发：最后一次与服务端同步的版本号
  baseNonce: null,  // 打开工作簿时服务端给的标识；换工作簿就会变
  lastSaveAt: null,
  activeStyle: null,
};

let view = null;

// 自动草稿：1.5s 防抖写 IndexedDB，崩溃/误关后恢复。
const DRAFT_KEY = 'docx-ai-draft-xlsx';
const DRAFT_DB = 'docx-ai';
const DRAFT_STORE = 'drafts';
let draftTimer = null;

function openDraftDb() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const req = indexedDB.open(DRAFT_DB, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(DRAFT_STORE)) db.createObjectStore(DRAFT_STORE);
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('indexedDB open failed'));
  });
}

async function draftPut(key, value) {
  try {
    const db = await openDraftDb();
    try {
      await new Promise((resolve, reject) => {
        const tx = db.transaction(DRAFT_STORE, 'readwrite');
        tx.objectStore(DRAFT_STORE).put(value, key);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  } catch (err) {
    console.warn('草稿写入失败（已忽略）', err);
  }
}

async function draftGet(key) {
  try {
    const db = await openDraftDb();
    try {
      return await new Promise((resolve, reject) => {
        const tx = db.transaction(DRAFT_STORE, 'readonly');
        const req = tx.objectStore(DRAFT_STORE).get(key);
        req.onsuccess = () => resolve(req.result == null ? null : req.result);
        req.onerror = () => reject(req.error);
      });
    } finally {
      db.close();
    }
  } catch {
    return null;
  }
}

async function draftDelete(key) {
  try {
    const db = await openDraftDb();
    try {
      await new Promise((resolve, reject) => {
        const tx = db.transaction(DRAFT_STORE, 'readwrite');
        tx.objectStore(DRAFT_STORE).delete(key);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  } catch { /* ignore */ }
}

function scheduleDraftSave() {
  if (draftTimer) clearTimeout(draftTimer);
  draftTimer = setTimeout(() => {
    draftTimer = null;
    saveDraftNow();
  }, 1500);
}

function saveDraftNow() {
  if (!state.dirty || !state.wb || state.readOnly) return;
  draftPut(DRAFT_KEY, {
    wb: state.wb,
    sheets: state.sheets,
    activeId: state.activeId,
    fileName: state.fileName,
    savedAt: Date.now(),
    serverRev: state.serverRev,
    serverNonce: state.baseNonce,
  });
}

// 其他标签保存后收到广播：本地干净就重新拉取，脏就提示。
let saveChannel = null;
try {
  if (typeof BroadcastChannel === 'function') {
    saveChannel = new BroadcastChannel('docx-ai-save');
    saveChannel.onmessage = (event) => {
      const msg = event.data || {};
      if (msg.kind && msg.kind !== 'xlsx') return;
      onRemoteSave(msg);
    };
  }
} catch { /* ignore */ }

function broadcastSaved(rev) {
  try {
    if (saveChannel) saveChannel.postMessage({ kind: 'xlsx', rev, t: Date.now() });
  } catch { /* ignore */ }
}

function onRemoteSave(msg) {
  if (!msg || msg.rev == null || Number(msg.rev) <= state.serverRev) return;
  if (state.dirty) {
    setStatus('其他标签已保存了工作簿，你的本地修改尚未保存');
    return;
  }
  setStatus('其他标签已保存，正在同步…');
  load();
}

function setStatus(text) {
  if (els.status) els.status.textContent = text || '';
}

function updateSaveLabel() {
  if (!els.save) return;
  if (state.readOnly) { els.save.textContent = '只读'; return; }
  els.save.textContent = state.dirty ? '保存 *' : '保存';
}

function markDirty() {
  state.dirty = true;
  updateSaveLabel();
  scheduleDraftSave();
}

function selectionSummary(info) {
  const sel = info && info.sel;
  if (!sel) return '';
  const rows = sel.r2 - sel.r1 + 1;
  const cols = sel.c2 - sel.c1 + 1;
  if (rows === 1 && cols === 1) return sel.ref;
  return `${sel.ref} · ${rows} 行 × ${cols} 列`;
}

function onSelect(info) {
  state.activeStyle = info.style || null;
  if (els.cellRef) els.cellRef.textContent = info.sel.ref;
  if (els.selInfo) els.selInfo.textContent = selectionSummary(info);
  if (els.formula && document.activeElement !== els.formula) {
    els.formula.value = info.raw || '';
  }
  updateFormatUI(info.style);
}

function setPressed(el, on) {
  if (!el) return;
  el.classList.toggle('active', !!on);
  el.setAttribute('aria-pressed', on ? 'true' : 'false');
}

function toColor6(value) {
  const s = String(value || '').replace(/^#/, '').trim();
  return /^[0-9a-fA-F]{6}$/.test(s) ? s.toUpperCase() : null;
}

function updateFormatUI(style) {
  const st = style || {};
  const font = st.font || {};
  setPressed(els.fmtBold, font.bold);
  setPressed(els.fmtItalic, font.italic);
  const h = (st.align && st.align.h) || 'left';
  setPressed(els.fmtAlignLeft, h === 'left');
  setPressed(els.fmtAlignCenter, h === 'center');
  setPressed(els.fmtAlignRight, h === 'right');
  const b = st.border || st.borders || null;
  const bordered = !!b && !!(b.all || b.top || b.right || b.bottom || b.left);
  const fullBorder = !!b && !!(b.all || (b.top && b.right && b.bottom && b.left));
  setPressed(els.fmtBorderOuter, bordered && !fullBorder);
  setPressed(els.fmtBorderAll, fullBorder);
  if (els.fmtFill) els.fmtFill.value = '#' + (st.fill || 'ffffff');
  if (els.fmtFontColor) els.fmtFontColor.value = '#' + (font.color || '1f2430');
  if (els.fmtNum) {
    const fmt = st.numFmt && st.numFmt !== 'General' ? String(st.numFmt) : '';
    const known = ['#,##0', '0.0%', '0.00'];
    els.fmtNum.value = known.includes(fmt) ? fmt : '';
    if (els.fmtNum.value !== fmt) els.fmtNum.value = '';
  }
}

function onEdit(active, text) {
  if (!els.formula) return;
  if (document.activeElement !== els.formula) els.formula.value = text || '';
  els.formula.classList.toggle('live', !!active);
}

function onDirty() {
  markDirty();
}

function renderTabs() {
  if (!els.tabs || !state.wb) return;
  els.tabs.textContent = '';
  for (const meta of state.wb.sheets || []) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'tab' + (meta.id === state.activeId ? ' active' : '');
    btn.textContent = meta.name || meta.id;
    btn.title = meta.name || meta.id;
    btn.addEventListener('click', () => switchSheet(meta.id));
    els.tabs.appendChild(btn);
  }
}

const MAX_SR_ROWS = 200;

function columnName(index) {
  let n = index + 1;
  let name = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    name = String.fromCharCode(65 + rem) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

// 读屏 / Ctrl+F 用的隐藏表格，最多 200 行，跟着当前 sheet 走。
function renderSrTable() {
  const host = els.sr;
  if (!host) return;
  host.textContent = '';
  const id = view && view.sheetId;
  const sheet = id ? state.sheets[id] : null;
  if (!sheet) return;

  const styles = Array.isArray(state.wb && state.wb.styles) ? state.wb.styles : [];
  const cells = sheet.cells && typeof sheet.cells === 'object' ? sheet.cells : {};
  let maxR = -1;
  let maxC = -1;
  for (const key of Object.keys(cells)) {
    const m = /^(\d+):(\d+)$/.exec(key);
    if (!m) continue;
    const r = Number(m[1]);
    const c = Number(m[2]);
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  const rows = Math.min(MAX_SR_ROWS, Math.max(Number(sheet.rowCount) || 0, maxR + 1));
  const cols = Math.max(Number(sheet.colCount) || 0, maxC + 1);
  if (rows <= 0 || cols <= 0) return;

  const table = document.createElement('table');
  const caption = document.createElement('caption');
  caption.textContent = `工作表：${sheet.name || sheet.id || ''}`;
  table.appendChild(caption);

  const thead = document.createElement('thead');
  const headRow = document.createElement('tr');
  const corner = document.createElement('th');
  corner.scope = 'col';
  headRow.appendChild(corner);
  for (let c = 0; c < cols; c += 1) {
    const th = document.createElement('th');
    th.scope = 'col';
    th.textContent = columnName(c);
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  for (let r = 0; r < rows; r += 1) {
    const tr = document.createElement('tr');
    const rowHead = document.createElement('th');
    rowHead.scope = 'row';
    rowHead.textContent = String(r + 1);
    tr.appendChild(rowHead);
    for (let c = 0; c < cols; c += 1) {
      const cell = cells[`${r}:${c}`];
      const tile = document.createElement('td');
      const text = cell ? formatCellText(cell, styles[Number(cell.s)] || null) : '';
      tile.textContent = text == null ? '' : String(text);
      tr.appendChild(tile);
    }
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);
  host.appendChild(table);
}

function switchSheet(id) {
  if (!view || id === state.activeId) return;
  view.commitEdit(null);
  state.activeId = id;
  view.setSheet(id);
  renderTabs();
  renderSrTable();
  view.focusInput();
}

function applyFormula() {
  if (!view || !els.formula) return;
  view.applyActiveText(els.formula.value);
  markDirty();
  els.formula.value = view.getActiveRaw();
  view.focusInput();
}

function restoreFormula() {
  if (!view || !els.formula) return;
  els.formula.value = view.getActiveRaw();
}

function updateZoomButtons() {
  if (!view) return;
  for (const btn of document.querySelectorAll('[data-zoom]')) {
    const z = Number(btn.getAttribute('data-zoom'));
    btn.classList.toggle('active', Math.abs(z - view.getZoom()) < 0.001);
  }
}

async function save(force = false) {
  if (state.readOnly) {
    setStatus('演示数据为只读，不能保存');
    return;
  }
  if (!state.wb || !view) return;
  view.commitEdit(null);
  if (els.save) els.save.disabled = true;
  setStatus('正在保存…');
  try {
    const sheets = {};
    for (const id of Object.keys(state.sheets)) sheets[id] = state.sheets[id];
    const wb = { ...state.wb, rev: (Number(state.wb.rev) || 0) + 1 };
    const bodyObj = { wb, sheets, baseRev: state.serverRev, baseNonce: state.baseNonce };
    if (force) bodyObj.force = true;
    const res = await fetch('/api/xlsx/save', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify(bodyObj),
    });
    const text = await res.text();
    let out = {};
    try { out = JSON.parse(text) || {}; } catch { out = {}; }
    if (res.status === 409) {
      // document-changed=工作簿被换；conflict=内容被别的标签改过。文案分流在 showConflict。
      showConflict(out);
      return;
    }
    if (!res.ok) {
      throw new Error('HTTP ' + res.status + (text ? ': ' + text.slice(0, 200) : ''));
    }
    state.wb.rev = wb.rev;
    state.dirty = false;
    state.serverRev = Number(out.rev) || state.serverRev + 1;
    // /api/xlsx/save 不回 openNonce：正常保存 nonce 不变；强制覆盖后本地 nonce
    // 可能已过期，清掉让后续保存不再带它（服务端只在带 baseNonce 时校验）。
    if (out.openNonce != null) state.baseNonce = String(out.openNonce);
    else if (force) state.baseNonce = null;
    state.lastSaveAt = Number(out.savedAt) || Date.now();
    if (draftTimer) { clearTimeout(draftTimer); draftTimer = null; }
    draftDelete(DRAFT_KEY);
    updateSaveLabel();
    const bytes = out.bytes ? ` · ${out.bytes} 字节` : '';
    const path = out.path ? ` → ${out.path}` : '';
    setStatus('已保存' + bytes + path);
    broadcastSaved(state.serverRev);
  } catch (err) {
    setStatus('保存失败：' + (err && err.message ? err.message : String(err)));
  } finally {
    if (els.save) els.save.disabled = false;
  }
}

function showConflict(out) {
  const info = out || {};
  const currentRev = info.currentRev;
  const message = info.reason === 'document-changed'
    ? '文档已被其他标签或会话替换，请重新加载'
    : '内容已被其他标签修改';
  const old = document.getElementById('xlsxConflict');
  if (old) old.remove();
  const box = document.createElement('div');
  box.id = 'xlsxConflict';
  box.setAttribute('role', 'alertdialog');
  box.style.cssText = [
    'position:fixed', 'right:24px', 'bottom:24px', 'z-index:9999',
    'max-width:340px', 'padding:14px 16px', 'border-radius:10px',
    'background:#fff7ed', 'border:1px solid #fdba74', 'color:#7c2d12',
    'box-shadow:0 10px 30px rgba(0,0,0,.18)', 'font-size:13px', 'line-height:1.6',
  ].join(';');
  const text = document.createElement('div');
  text.textContent = message
    + (currentRev != null ? `（服务端版本 ${currentRev}）` : '')
    + '，请选择处理方式：';
  const row = document.createElement('div');
  row.style.cssText = 'display:flex;gap:8px;margin-top:10px;justify-content:flex-end';
  const reloadBtn = document.createElement('button');
  reloadBtn.type = 'button';
  reloadBtn.textContent = '重新加载';
  reloadBtn.style.cssText = 'padding:6px 12px;border-radius:6px;border:1px solid #d6d3d1;background:#fff;cursor:pointer';
  reloadBtn.addEventListener('click', () => { box.remove(); load(); });
  const forceBtn = document.createElement('button');
  forceBtn.type = 'button';
  forceBtn.textContent = '强制覆盖';
  forceBtn.style.cssText = 'padding:6px 12px;border-radius:6px;border:1px solid #ea580c;background:#ea580c;color:#fff;cursor:pointer';
  forceBtn.addEventListener('click', () => {
    box.remove();
    setStatus('强制覆盖中…');
    save(true);
  });
  row.appendChild(reloadBtn);
  row.appendChild(forceBtn);
  box.appendChild(text);
  box.appendChild(row);
  document.body.appendChild(box);
  setStatus(message);
}

function showDraftPrompt(draft) {
  const old = document.getElementById('xlsxDraftPrompt');
  if (old) old.remove();
  const box = document.createElement('div');
  box.id = 'xlsxDraftPrompt';
  box.setAttribute('role', 'alertdialog');
  box.style.cssText = [
    'position:fixed', 'right:24px', 'bottom:24px', 'z-index:9999',
    'max-width:340px', 'padding:14px 16px', 'border-radius:10px',
    'background:#eff6ff', 'border:1px solid #93c5fd', 'color:#1e3a8a',
    'box-shadow:0 10px 30px rgba(0,0,0,.18)', 'font-size:13px', 'line-height:1.6',
  ].join(';');
  const when = draft && draft.savedAt ? new Date(draft.savedAt).toLocaleString() : '';
  const text = document.createElement('div');
  text.textContent = `发现未保存的修改${when ? `（${when}）` : ''}，是否恢复？`;
  const row = document.createElement('div');
  row.style.cssText = 'display:flex;gap:8px;margin-top:10px;justify-content:flex-end';
  const restoreBtn = document.createElement('button');
  restoreBtn.type = 'button';
  restoreBtn.textContent = '恢复';
  restoreBtn.style.cssText = 'padding:6px 12px;border-radius:6px;border:1px solid #2563eb;background:#2563eb;color:#fff;cursor:pointer';
  const discardBtn = document.createElement('button');
  discardBtn.type = 'button';
  discardBtn.textContent = '丢弃';
  discardBtn.style.cssText = 'padding:6px 12px;border-radius:6px;border:1px solid #d6d3d1;background:#fff;cursor:pointer';
  restoreBtn.addEventListener('click', () => {
    box.remove();
    if (!draft || !draft.wb || !draft.sheets) return;
    state.wb = draft.wb;
    state.sheets = normalizeSheets(draft.sheets);
    state.source = 'server';
    state.fileName = draft.fileName || state.fileName;
    state.serverRev = Number(draft.serverRev) || state.serverRev;
    if (draft.serverNonce != null) state.baseNonce = String(draft.serverNonce);
    applyReadOnly(false);
    finishLoad('已恢复未保存的修改');
    state.activeId = draft.activeId || state.activeId;
    if (state.activeId && view) {
      view.setSheet(state.activeId);
      renderTabs();
      renderSrTable();
    }
    state.dirty = true;
    updateSaveLabel();
  });
  discardBtn.addEventListener('click', () => {
    box.remove();
    draftDelete(DRAFT_KEY);
    setStatus('已丢弃未保存的修改');
  });
  row.appendChild(discardBtn);
  row.appendChild(restoreBtn);
  box.appendChild(text);
  box.appendChild(row);
  document.body.appendChild(box);
}

async function maybeOfferDraft(payload) {
  const draft = await draftGet(DRAFT_KEY);
  if (!draft || !draft.wb) return;
  const draftRev = Number(draft.serverRev) || 0;
  const serverRev = Number(payload && payload.serverRev) || 0;
  const serverSavedAt = Number(payload && payload.lastSaveAt) || 0;
  const draftSavedAt = Number(draft.savedAt) || 0;
  const newer = draftRev >= serverRev && draftSavedAt > serverSavedAt;
  if (newer) showDraftPrompt(draft);
}

// ---------------------------------------------------------------- 打开 / 下载 / 最近文件

const RECENT_KEY = 'docxai.recent.v1';

function rememberRecent(name, type) {
  if (!name) return;
  try {
    const raw = localStorage.getItem(RECENT_KEY);
    const parsed = JSON.parse(raw || '[]');
    const list = Array.isArray(parsed) ? parsed : [];
    const next = [{ name: String(name), type }, ...list.filter((it) =>
      it && !(it.name === name && it.type === type))].slice(0, 5);
    localStorage.setItem(RECENT_KEY, JSON.stringify(next));
  } catch { /* 隐私模式 / 配额满都不影响主流程 */ }
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => {
      const text = String(fr.result || '');
      const comma = text.indexOf(',');
      resolve(comma >= 0 ? text.slice(comma + 1) : '');
    };
    fr.onerror = () => reject(fr.error || new Error('读取文件失败'));
    fr.readAsDataURL(file);
  });
}

function fileNameFromDisposition(value, fallback) {
  const text = String(value || '');
  const star = /filename\*=UTF-8''([^;]+)/i.exec(text);
  if (star) {
    try { return decodeURIComponent(star[1].trim()); } catch { /* ignore */ }
  }
  const plain = /filename="?([^";]+)"?/i.exec(text);
  return plain ? plain[1].trim() : fallback;
}

function triggerDownload(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => { try { URL.revokeObjectURL(url); } catch { /* ignore */ } }, 30000);
}

async function openFile(file) {
  if (!file) return;
  const lower = String(file.name || '').toLowerCase();
  if (!lower.endsWith('.xlsx')) {
    setStatus('只支持 .xlsx 文件');
    return;
  }
  if (file.size > 20 * 1024 * 1024) {
    setStatus('文件超过 20MB，打不开');
    return;
  }
  if (els.open) els.open.disabled = true;
  setStatus(`正在打开 ${file.name}…`);
  try {
    const dataBase64 = await fileToBase64(file);
    const res = await fetch('/api/open', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ type: 'xlsx', name: file.name, dataBase64 }),
    });
    const payload = await res.json().catch(() => ({}));
    if (!res.ok || payload.ok !== true) throw new Error(payload.error || `HTTP ${res.status}`);
    if (!payload.wb || payload.sheets == null) throw new Error('返回格式不符合契约');
    state.wb = payload.wb;
    state.sheets = normalizeSheets(payload.sheets);
    state.source = 'server';
    state.fileName = payload.name || file.name;
    state.serverRev = Number(payload.serverRev) || 0;
    state.baseNonce = payload.openNonce != null ? String(payload.openNonce) : null;
    state.lastSaveAt = Number(payload.lastSaveAt) || null;
    if (draftTimer) { clearTimeout(draftTimer); draftTimer = null; }
    draftDelete(DRAFT_KEY);   // 换工作簿，旧草稿作废
    hideLoadError();
    applyReadOnly(false);
    finishLoad(`已打开 ${state.fileName}`);
    rememberRecent(state.fileName, 'xlsx');
  } catch (err) {
    setStatus('打开失败：' + (err && err.message ? err.message : String(err)));
    if (view) view.focusInput();
  } finally {
    if (els.open) els.open.disabled = false;
    if (els.openInput) els.openInput.value = '';
  }
}

async function downloadXlsx() {
  if (!state.wb) return;
  if (state.readOnly) {
    setStatus('演示数据为只读，不能下载');
    return;
  }
  if (els.download) els.download.disabled = true;
  setStatus('准备下载…');
  try {
    if (state.dirty) {
      await save();
      if (state.dirty) throw new Error('保存失败，未下载');
    }
    const res = await fetch('/api/export?type=xlsx', { cache: 'no-store' });
    if (!res.ok) {
      const payload = await res.json().catch(() => ({}));
      throw new Error(payload.error || `HTTP ${res.status}`);
    }
    const blob = await res.blob();
    const name = fileNameFromDisposition(res.headers.get('content-disposition'),
      state.fileName || 'workbook.xlsx');
    triggerDownload(blob, name);
    setStatus(`已下载 ${name}`);
  } catch (err) {
    setStatus('下载失败：' + (err && err.message ? err.message : String(err)));
  } finally {
    if (els.download) els.download.disabled = false;
    if (view) view.focusInput();
  }
}

function prepareModel() {
  const wb = state.wb;
  if (!Array.isArray(wb.styles)) wb.styles = [];

  const seen = new Set();
  const list = [];
  if (Array.isArray(wb.sheets)) {
    wb.sheets.forEach((meta, i) => {
      if (!meta || !state.sheets[meta.id] || seen.has(meta.id)) return;
      const sheet = state.sheets[meta.id];
      sheet.id = meta.id;
      sheet.name = meta.name || sheet.name || meta.id;
      sheet.index = Number.isFinite(meta.index) ? meta.index : i;
      if (!sheet.cells || typeof sheet.cells !== 'object') sheet.cells = {};
      if (!Array.isArray(sheet.merges)) sheet.merges = [];
      seen.add(meta.id);
      list.push({ id: meta.id, name: sheet.name, index: sheet.index });
    });
  }
  for (const id of Object.keys(state.sheets)) {
    if (seen.has(id)) continue;
    const sheet = state.sheets[id];
    sheet.id = id;
    sheet.name = sheet.name || id;
    sheet.index = Number.isFinite(sheet.index) ? sheet.index : list.length;
    if (!sheet.cells || typeof sheet.cells !== 'object') sheet.cells = {};
    if (!Array.isArray(sheet.merges)) sheet.merges = [];
    list.push({ id, name: sheet.name, index: sheet.index });
  }
  list.sort((a, b) => a.index - b.index);
  wb.sheets = list;

  // 读取端没求值的公式，这里补算一次，保证首屏能看到结果
  for (const id of Object.keys(state.sheets)) recalcSheet(state.sheets[id]);
}

function hideLoadError() {
  if (els.loadError) els.loadError.hidden = true;
}

function humanizeLoadError(err) {
  const msg = err && err.message ? err.message : String(err || '');
  if (/Failed to fetch|NetworkError|Load failed|fetch failed|ERR_/i.test(msg)) {
    return '连不上服务端，请确认服务还在运行。';
  }
  const http = /HTTP\s*(\d{3})/i.exec(msg);
  if (http) return `服务端返回了 HTTP ${http[1]}，请稍后重试。`;
  if (/格式|契约|返回格式/.test(msg)) return '服务端返回的数据不完整。';
  return '发生了一个错误，请重试；详细信息已输出到控制台。';
}

function showLoadError(err) {
  console.error(err);
  const msg = humanizeLoadError(err);
  if (els.loading) els.loading.hidden = true;
  if (els.loadErrorText) els.loadErrorText.textContent = msg;
  if (els.loadError) els.loadError.hidden = false;
  setStatus('加载失败：' + msg);
}

function applyReadOnly(on) {
  state.readOnly = !!on;
  if (els.banner) els.banner.hidden = !state.readOnly;
  if (els.save) {
    els.save.disabled = state.readOnly;
    els.save.title = state.readOnly ? '演示数据只读，不能保存' : '保存 (Ctrl+S)';
  }
  updateSaveLabel();
}

function finishLoad(statusText) {
  prepareModel();
  const first = state.wb.sheets[0];
  state.activeId = first ? first.id : null;
  view.setData(state.wb, state.sheets);
  state.activeId = view.sheetId;
  // 新打开 / 新建的工作簿必须从干净的撤销栈开始，别能把上一份表的操作撤回来。
  if (Array.isArray(view.undoStack)) view.undoStack.length = 0;
  if (Array.isArray(view.redoStack)) view.redoStack.length = 0;
  renderTabs();
  renderSrTable();
  updateZoomButtons();
  state.dirty = false;
  updateSaveLabel();
  if (els.loading) els.loading.hidden = true;
  if (els.title) {
    const title = state.fileName || (state.wb.meta && state.wb.meta.title) || 'sample1.xlsx';
    els.title.textContent = title;
    document.title = title + ' · 表格';
  }
  if (statusText) setStatus(statusText);
  else if (state.wb.sheets.length === 0) setStatus('工作簿里没有工作表');
  view.focusInput();
}

function loadDemo(reason) {
  const demo = createDemoWorkbook();
  state.wb = demo.wb;
  state.sheets = demo.sheets;
  state.source = 'demo';
  state.fileName = '演示数据.xlsx';
  applyReadOnly(true);
  finishLoad(reason || '已加载演示数据 · 只读');
}

async function load() {
  hideLoadError();
  applyReadOnly(false);
  setStatus('正在加载 /api/xlsx …');
  let data;
  try {
    const res = await fetch('/api/xlsx', { cache: 'no-store' });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    data = await res.json();
    if (!data || !data.wb || data.sheets == null) throw new Error('返回格式不符合契约');
  } catch (err) {
    // 保留已渲染的内容：重试失败时不能把演示数据的只读横幅顺手丢掉。
    applyReadOnly(state.source === 'demo');
    showLoadError(err);
    return;
  }
  state.wb = data.wb;
  state.sheets = normalizeSheets(data.sheets);
  state.source = 'server';
  state.fileName = data.name || (state.wb.meta && state.wb.meta.title) || 'sample1.xlsx';
  state.serverRev = Number(data.serverRev) || 0;
  state.baseNonce = data.openNonce != null ? String(data.openNonce) : null;
  state.lastSaveAt = Number(data.lastSaveAt) || null;
  try {
    finishLoad(`已加载 ${state.wb.sheets.length} 个工作表`);
    maybeOfferDraft(data).catch((err) => console.warn('草稿检查失败', err));
  } catch (err) {
    showLoadError(err);
  }
}


// ---------------------------------------------------------------- 格式工具栏

function applyFormat(patch) {
  if (!view) return;
  view.formatSelection(patch);
  view.focusInput();
}

function toggleFontProp(prop) {
  const font = (state.activeStyle && state.activeStyle.font) || {};
  applyFormat({ font: { [prop]: !font[prop] } });
}

function setViewMenu(open) {
  if (!els.viewMenu) return;
  els.viewMenu.hidden = !open;
  if (els.viewBtn) els.viewBtn.setAttribute('aria-expanded', open ? 'true' : 'false');
}

function hideCtxMenu() {
  if (!els.ctxMenu) return;
  els.ctxMenu.hidden = true;
  els.ctxMenu.textContent = '';
}

function showCtxMenu(x, y, r, c) {
  if (!els.ctxMenu || !view) return;
  els.ctxMenu.textContent = '';
  const items = [
    ['插入行（上方）', () => view.insertRowsAt(r, 1)],
    ['插入列（左侧）', () => view.insertColsAt(c, 1)],
    ['冻结到当前行', () => view.setFrozen(r + 1, view.getFrozen().col)],
    ['冻结到当前列', () => view.setFrozen(view.getFrozen().row, c + 1)],
  ];
  for (const [label, run] of items) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.setAttribute('role', 'menuitem');
    btn.textContent = label;
    btn.addEventListener('click', () => {
      hideCtxMenu();
      run();
      view.focusInput();
    });
    els.ctxMenu.appendChild(btn);
  }
  const maxX = Math.max(8, window.innerWidth - 180);
  const maxY = Math.max(8, window.innerHeight - 170);
  els.ctxMenu.style.left = Math.min(x, maxX) + 'px';
  els.ctxMenu.style.top = Math.min(y, maxY) + 'px';
  els.ctxMenu.hidden = false;
}

function bindFormatBar() {
  if (els.fmtBold) els.fmtBold.addEventListener('click', () => { toggleFontProp('bold'); });
  if (els.fmtItalic) els.fmtItalic.addEventListener('click', () => { toggleFontProp('italic'); });
  if (els.fmtAlignLeft) els.fmtAlignLeft.addEventListener('click', () => applyFormat({ align: { h: 'left' } }));
  if (els.fmtAlignCenter) els.fmtAlignCenter.addEventListener('click', () => applyFormat({ align: { h: 'center' } }));
  if (els.fmtAlignRight) els.fmtAlignRight.addEventListener('click', () => applyFormat({ align: { h: 'right' } }));
  if (els.fmtBorderOuter) els.fmtBorderOuter.addEventListener('click', () => { if (view) view.applyBorder('outer'); view.focusInput(); });
  if (els.fmtBorderAll) els.fmtBorderAll.addEventListener('click', () => { if (view) view.applyBorder('all'); view.focusInput(); });
  if (els.fmtFill) els.fmtFill.addEventListener('input', () => applyFormat({ fill: toColor6(els.fmtFill.value) }));
  if (els.fmtFillClear) els.fmtFillClear.addEventListener('click', () => applyFormat({ fill: null }));
  if (els.fmtFontColor) els.fmtFontColor.addEventListener('input', () => applyFormat({ font: { color: toColor6(els.fmtFontColor.value) } }));
  if (els.fmtFontClear) els.fmtFontClear.addEventListener('click', () => applyFormat({ font: { color: null } }));
  if (els.fmtNum) els.fmtNum.addEventListener('change', () => applyFormat({ numFmt: els.fmtNum.value || null }));
  if (els.insertRow) els.insertRow.addEventListener('click', () => { if (view) view.insertRows(); view.focusInput(); });
  if (els.insertCol) els.insertCol.addEventListener('click', () => { if (view) view.insertCols(); view.focusInput(); });

  if (els.viewBtn && els.viewMenu) {
    els.viewBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      setViewMenu(els.viewMenu.hidden);
    });
  }
  if (els.freezeRow) els.freezeRow.addEventListener('click', () => {
    setViewMenu(false);
    if (view) view.setFrozen(view.anchor.r + 1, view.getFrozen().col);
    view.focusInput();
  });
  if (els.freezeCol) els.freezeCol.addEventListener('click', () => {
    setViewMenu(false);
    if (view) view.setFrozen(view.getFrozen().row, view.anchor.c + 1);
    view.focusInput();
  });
  if (els.freezeNone) els.freezeNone.addEventListener('click', () => {
    setViewMenu(false);
    if (view) view.setFrozen(0, 0);
    view.focusInput();
  });

  if (els.stage) {
    els.stage.addEventListener('contextmenu', (e) => {
      if (!view || !view.sheet) return;
      const p = view._point(e);
      const cell = view._cellAt(p.x, p.y);
      if (!cell) return;
      e.preventDefault();
      view.commitEdit(null);
      view.anchor = { r: cell.r, c: cell.c };
      view.focus = { r: cell.r, c: cell.c };
      view._afterSelect();
      showCtxMenu(e.clientX, e.clientY, cell.r, cell.c);
    });
  }

  document.addEventListener('mousedown', (e) => {
    if (els.viewMenu && !els.viewMenu.hidden
      && !els.viewMenu.contains(e.target) && e.target !== els.viewBtn) {
      setViewMenu(false);
    }
    if (els.ctxMenu && !els.ctxMenu.hidden && !els.ctxMenu.contains(e.target)) {
      hideCtxMenu();
    }
  });
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      setViewMenu(false);
      hideCtxMenu();
    }
  });
}

function bindToolbar() {
  if (els.open) {
    els.open.addEventListener('click', () => {
      if (!els.openInput) return;
      els.openInput.value = '';
      els.openInput.click();
    });
  }
  if (els.openInput) {
    els.openInput.addEventListener('change', () => {
      const file = els.openInput.files && els.openInput.files[0];
      openFile(file).finally(() => { if (view) view.focusInput(); });
    });
  }
  if (els.download) {
    els.download.addEventListener('click', () => { downloadXlsx(); });
  }
  if (els.stage) {
    els.stage.addEventListener('dragover', (event) => {
      if (!event.dataTransfer) return;
      event.preventDefault();
      event.dataTransfer.dropEffect = 'copy';
      els.stage.classList.add('drop-active');
    });
    els.stage.addEventListener('dragleave', (event) => {
      if (event.target === els.stage) els.stage.classList.remove('drop-active');
    });
    els.stage.addEventListener('drop', (event) => {
      event.preventDefault();
      els.stage.classList.remove('drop-active');
      const file = event.dataTransfer && event.dataTransfer.files
        ? event.dataTransfer.files[0] : null;
      openFile(file).finally(() => { if (view) view.focusInput(); });
    });
  }
  if (els.save) {
    els.save.addEventListener('click', async () => {
      try { await save(); } finally { if (view) view.focusInput(); }
    });
  }
  for (const btn of document.querySelectorAll('[data-zoom]')) {
    btn.addEventListener('click', () => {
      if (!view) return;
      view.setZoom(Number(btn.getAttribute('data-zoom')));
      updateZoomButtons();
      view.focusInput();
    });
  }
  const statusbar = document.querySelector('.statusbar');
  if (statusbar) {
    statusbar.addEventListener('mousedown', (e) => {
      e.preventDefault();
      if (view) view.focusInput();
    });
  }
  if (els.retry) els.retry.addEventListener('click', () => { load(); });
  if (els.demo) els.demo.addEventListener('click', () => {
    hideLoadError();
    try { loadDemo(); } catch (err) { showLoadError(err); }
  });
  if (els.formula) {
    els.formula.addEventListener('focus', () => {
      if (view && view.isEditing()) view.commitEdit(null);
    });
    els.formula.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        applyFormula();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        restoreFormula();
        els.formula.blur();
        if (view) view.focusInput();
      } else if (e.key === 'Tab') {
        e.preventDefault();
        applyFormula();
      }
    });
  }
  window.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const key = String(e.key || '');
    if (mod && (key === 's' || key === 'S')) {
      e.preventDefault();
      save();
      return;
    }
    if (!view) return;
    // 焦点被按钮/状态栏抢走时，快捷键和可打印字符仍要落到表格上。
    if (mod && !e.altKey && document.activeElement === document.body) {
      const k = key.toLowerCase();
      if (k === 'z' && !e.shiftKey) {
        e.preventDefault();
        view.undo();
        view.focusInput();
        return;
      }
      if ((k === 'z' && e.shiftKey) || k === 'y') {
        e.preventDefault();
        view.redo();
        view.focusInput();
        return;
      }
      if (k === 'c') {
        e.preventDefault();
        view.copySelection();
        return;
      }
      if (k === 'x') {
        e.preventDefault();
        view.cutSelection();
        return;
      }
      if (k === 'v') {
        if (view.canReadClipboard()) {
          e.preventDefault();
          view.pasteFromClipboard();
        }
        return;
      }
    }
    if (!mod && !e.altKey && !e.isComposing
        && document.activeElement === document.body
        && key.length === 1 && view.typeKey(key)) {
      e.preventDefault();
    }
  });

  window.addEventListener('beforeunload', (e) => {
    if (!state.dirty) return;
    e.preventDefault();
    e.returnValue = '';
  });
}

// ---------------------------------------------------------------- 行懒加载
// /api/xlsx 只回前 1000 行；滚到没加载的区域时按行拉 /api/xlsx/rows，
// 合并进同一个 sheet.cells 对象（视图读的就是这个引用），再重绘。

const ROW_FETCH_COUNT = 1000;

let lazyTimer = null;
let lazyInflight = false;
let origRedraw = null;

function normalizeRanges(ranges) {
  const out = [];
  if (!Array.isArray(ranges)) return out;
  for (const r of ranges) {
    if (!Array.isArray(r) || r.length < 2) continue;
    const a = Math.floor(Number(r[0]));
    const b = Math.floor(Number(r[1]));
    if (Number.isFinite(a) && Number.isFinite(b)) out.push([Math.min(a, b), Math.max(a, b)]);
  }
  out.sort((x, y) => x[0] - y[0]);
  return out;
}

function addLoadedRange(sheet, start, end) {
  const ranges = normalizeRanges(sheet.loadedRanges);
  ranges.push([start, end]);
  ranges.sort((a, b) => a[0] - b[0]);
  const merged = [];
  for (const [a, b] of ranges) {
    const last = merged[merged.length - 1];
    if (last && a <= last[1] + 1) last[1] = Math.max(last[1], b);
    else merged.push([a, b]);
  }
  sheet.loadedRanges = merged;
}

function uncoveredRanges(sheet, start, end) {
  const ranges = normalizeRanges(sheet.loadedRanges);
  const gaps = [];
  let cur = start;
  for (const [a, b] of ranges) {
    if (b < cur) continue;
    if (a > end) break;
    if (a > cur) gaps.push([cur, Math.min(a - 1, end)]);
    cur = Math.max(cur, b + 1);
    if (cur > end) break;
  }
  if (cur <= end) gaps.push([cur, end]);
  return gaps;
}

async function fetchRows(sheet, start, end) {
  const count = Math.min(ROW_FETCH_COUNT, end - start + 1);
  const url = '/api/xlsx/rows?sheet=' + encodeURIComponent(sheet.id)
    + '&start=' + start + '&count=' + count;
  const res = await fetch(url, { cache: 'no-store' });
  if (!res.ok) throw new Error('HTTP ' + res.status);
  const data = await res.json();
  if (!data || !data.cells || typeof data.cells !== 'object') {
    throw new Error('rows 接口返回格式不对');
  }
  if (!sheet.cells || typeof sheet.cells !== 'object') sheet.cells = {};
  Object.assign(sheet.cells, data.cells);
  if (data.rowHeights && typeof data.rowHeights === 'object') {
    if (!sheet.rowHeights || typeof sheet.rowHeights !== 'object') sheet.rowHeights = {};
    Object.assign(sheet.rowHeights, data.rowHeights);
  }
  const s = Number.isFinite(Number(data.start)) ? Number(data.start) : start;
  const e = Number.isFinite(Number(data.end)) ? Number(data.end) - 1 : start + count - 1;
  addLoadedRange(sheet, s, Math.max(e, s));
  recalcSheet(sheet);
  return data;
}

async function loadVisibleRows() {
  if (lazyInflight || state.source !== 'server') return;
  if (!view || !view.sheet || typeof view._visibleRows !== 'function') return;
  const sheet = view.sheet;
  if (!Array.isArray(sheet.loadedRanges)) return;
  const vr = view._visibleRows(view._view());
  if (!vr) return;
  const gaps = uncoveredRanges(sheet, Math.max(0, vr.start - 20), vr.end + 20);
  if (!gaps.length) return;
  lazyInflight = true;
  try {
    for (const [a, b] of gaps) {
      let s = a;
      while (s <= b) {
        const e = Math.min(b, s + ROW_FETCH_COUNT - 1);
        await fetchRows(sheet, s, e);
        s = e + 1;
      }
    }
  } catch (err) {
    setStatus('加载行失败：' + (err && err.message ? err.message : String(err)));
    return;
  } finally {
    lazyInflight = false;
  }
  if (view && view.sheet === sheet && origRedraw) origRedraw();
}

function installLazyLoader() {
  if (!view || origRedraw) return;
  origRedraw = view.redraw.bind(view);
  view.redraw = (...args) => {
    origRedraw(...args);
    if (lazyTimer) clearTimeout(lazyTimer);
    lazyTimer = setTimeout(() => {
      lazyTimer = null;
      loadVisibleRows();
    }, 40);
  };
}

function boot() {
  if (!els.canvas) {
    setStatus('页面缺少 #grid 画布');
    return;
  }
  view = new XlsxView({
    canvas: els.canvas,
    onSelect,
    onEdit,
    onDirty,
    onStatus: setStatus,
  });
  bindFormatBar();
  bindToolbar();
  installLazyLoader();
  updateSaveLabel();
  window.__xlsx = {
    view,
    state,
    save,
    load,
    loadRows: loadVisibleRows,
    getSelection: () => view.getSelection(),
    openFile,
    download: downloadXlsx,
    draft: {
      key: DRAFT_KEY,
      get: () => draftGet(DRAFT_KEY),
      put: (value) => draftPut(DRAFT_KEY, value),
      clear: () => draftDelete(DRAFT_KEY),
    },
  };
  load().catch((err) => { showLoadError(err); });
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', boot, { once: true });
} else {
  boot();
}
