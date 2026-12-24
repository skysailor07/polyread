import './style.css';
import { FolderOpen, Save, Undo2, Redo2, Printer, Repeat2, ZoomIn, ZoomOut, X, FilePlus2, Search, Menu, FileText, Sheet, Presentation, FileType, House } from 'lucide';
import { h, icon, btn, sep, menu, modal, toast, busy, errText, clamp } from './ui.js';
import { convertDialog, toPdfBytes, printPdf } from './convert.js';
import { newDocx, newXlsx, newPptx } from './blank.js';

const { native } = window;
const KIND = {
  pdf: { name: 'PDF', icon: FileType, load: () => import('./pdf/editor.js') },
  docx: { name: 'Word', icon: FileText, load: () => import('./docx/editor.jsx') },
  xlsx: { name: 'Excel', icon: Sheet, load: () => import('./xlsx/editor.js') },
  pptx: { name: 'PowerPoint', icon: Presentation, load: () => import('./pptx/editor.js') },
};
const LEGACY = { doc: 'docx', xls: 'xlsx', csv: 'xlsx', ppt: 'pptx' };
const extOf = (n) => n.split('.').pop().toLowerCase();
const stem = (n) => n.replace(/\.[^.]+$/, '');

const tabs = [];
let active = null;

const tabbar = h('div.tabs', { role: 'tablist' });
const toolSlot = h('div.toolslot');
const stage = h('main.stage');
const statusLeft = h('span'), statusRight = h('span');
const zoomLabel = h('button.zoomlabel', { type: 'button', title: '重設為 100%', onclick: () => active?.ed.setZoom(1) }, '100%');
const bSave = btn(Save, '儲存 (Ctrl+S)', () => save(active));
const bUndo = btn(Undo2, '復原 (Ctrl+Z)', () => active?.ed.undo());
const bRedo = btn(Redo2, '重做 (Ctrl+Y)', () => active?.ed.redo());
const bFind = btn(Search, '尋找 (Ctrl+F)', () => active?.ed.find?.());
const bPrint = btn(Printer, '列印 (Ctrl+P)', () => print());
const bConvert = btn(Repeat2, '轉檔', () => openConvert(), { label: '轉檔' });
const bMenu = btn(Menu, '檔案選單', () => fileMenu());
const commandBar = h('div.commands', bMenu, btn(FolderOpen, '開啟 (Ctrl+O)', () => openFiles()), bSave, sep(), bUndo, bRedo, bFind, sep(), toolSlot, h('div.grow'), bPrint, bConvert);
const statusbar = h('footer.status', statusLeft, h('div.grow'), statusRight,
  btn(ZoomOut, '縮小 (Ctrl+-)', () => zoomBy(-1)), zoomLabel, btn(ZoomIn, '放大 (Ctrl++)', () => zoomBy(1)));
const bHome = btn(House, '首頁', () => activate(null));
document.getElementById('app').append(h('header.titlebar', bHome, tabbar), commandBar, stage, statusbar);

/* ---------- tabs ---------- */
function renderTabs() {
  tabbar.replaceChildren(...tabs.map((t) => h('div', { className: `tab ${t.kind}${t === active ? ' active' : ''}`, role: 'tab', tabIndex: 0, 'aria-selected': String(t === active), title: t.path || t.name,
    onclick: () => activate(t), onkeydown: (e) => { if (e.key === 'Enter') activate(t); }, onauxclick: (e) => { if (e.button === 1) closeTab(t); } },
  icon(KIND[t.kind].icon, 15), h('span.tabname', t.name), t.dirty ? h('span.dot', { title: '尚未儲存' }) : null,
  h('button.tabx', { type: 'button', title: '關閉 (Ctrl+W)', 'aria-label': `關閉 ${t.name}`, onclick: (e) => { e.stopPropagation(); closeTab(t); } }, icon(X, 13)))));
  bHome.setOn(!active);
}
function refresh() {
  const ed = active?.ed;
  bSave.disabled = !active || (!active.dirty && !!active.path) || !!ed?.readOnly;
  bUndo.disabled = !ed?.canUndo?.(); bRedo.disabled = !ed?.canRedo?.();
  bFind.disabled = !ed?.find; bPrint.disabled = !active;
  zoomLabel.textContent = ed ? `${Math.round(ed.getZoom() * 100)}%` : '';
  statusbar.classList.toggle('idle', !ed);
  statusLeft.textContent = ed?.status?.() ?? '';
  statusRight.textContent = active ? (active.dirty ? '尚未儲存' : active.path ? '已儲存' : '新文件') : '';
  document.title = active ? `${active.name} - PolyRead` : 'PolyRead';
}
function activate(t) {
  document.activeElement?.blur?.();
  active?.ed.deactivate?.();
  active = t;
  for (const x of tabs) x.ed.el.hidden = x !== t;
  home.hidden = !!t;
  toolSlot.replaceChildren(...(t?.ed.toolbar ? [t.ed.toolbar] : []));
  document.body.dataset.kind = t?.kind ?? '';
  if (!t) renderHome();
  renderTabs(); refresh();
  t?.ed.activate?.();
}

async function addTab({ bytes, name, kind, path = null, mtime = null, dirty = false }) {
  const mod = await KIND[kind].load();
  const tab = { name, kind, path, mtime, dirty, version: 0 };
  const ctx = {
    changed: () => { tab.version++; if (!tab.dirty) { tab.dirty = true; renderTabs(); } if (tab === active) refresh(); },
    refresh: () => { if (tab === active) refresh(); },
    name: () => tab.name,
  };
  tab.ed = new mod.default(ctx);
  tab.ed.el.classList.add('doc');
  tab.ed.el.hidden = true;
  stage.append(tab.ed.el);
  try {
    // Editors measure themselves, so the pane has to be visible while loading.
    tab.ed.el.hidden = false; home.hidden = true; for (const x of tabs) x.ed.el.hidden = true;
    await tab.ed.load(bytes, name);
  } catch (e) {
    tab.ed.destroy?.(); tab.ed.el.remove();
    activate(active);
    throw e;
  }
  tabs.push(tab);
  activate(tab);
  return tab;
}

async function openPath(path) {
  const same = tabs.find((t) => t.path?.toLowerCase() === path.toLowerCase());
  if (same) return activate(same);
  const done = busy('正在開啟…');
  try {
    const { bytes, mtime, name } = await native.read(path);
    const ext = extOf(name);
    if (LEGACY[ext]) {
      const kind = LEGACY[ext];
      try {
        const out = await native.officeConvert(bytes, ext, kind);
        await addTab({ bytes: out, name: `${stem(name)}.${kind}`, kind, dirty: true });
        toast(`已把 .${ext} 轉成 .${kind} 開啟，原檔不會被更動。請另存新檔。`);
      } catch (e) {
        if (/NO_OFFICE/.test(errText(e))) throw new Error(`開啟 .${ext} 需要電腦裝有 Microsoft Office。請先把檔案另存成 .${kind}。`);
        throw e;
      }
    } else if (KIND[ext]) await addTab({ bytes, name, kind: ext, path, mtime });
    else throw new Error(`不支援 .${ext} 檔案`);
  } catch (e) {
    console.error(e);
    if (e?.name !== 'Cancelled') toast(`無法開啟「${path.split(/[\\/]/).pop()}」：${errText(e)}`, 'error');
    if (!active) renderHome();
  } finally { done(); }
}
async function openFiles() { for (const p of await native.openDialog()) await openPath(p); }

async function save(t, as = false) {
  if (!t || t.saving) return false;
  if (t.ed.readOnly) { toast(t.ed.readOnly, 'error'); return false; }
  let path = t.path;
  if (as || !path) {
    path = await native.saveDialog(t.path && as ? t.path : t.name, t.kind);
    if (!path) return false;
    const other = tabs.find((x) => x !== t && x.path?.toLowerCase() === path.toLowerCase());
    if (other) { toast('這個檔案已在另一個分頁開啟，請換一個檔名', 'error'); return false; }
  } else {
    const now = await native.mtime(path);
    if (now && t.mtime && Math.abs(now - t.mtime) > 1) {
      const r = await native.ask({ message: `「${t.name}」已被其他程式修改`, detail: '繼續儲存會蓋掉那些修改。', buttons: ['覆寫', '另存新檔', '取消'], cancelId: 2 });
      if (r === 1) return save(t, true);
      if (r !== 0) return false;
    }
  }
  t.saving = true;
  const done = busy('正在儲存…');
  try {
    const version = t.version;
    const bytes = await t.ed.save();
    const r = await native.write(path, bytes);
    Object.assign(t, { path, mtime: r.mtime, name: r.name });
    if (t.version === version) t.dirty = false;
    t.ed.saved?.();
    renderTabs(); refresh(); toast('已儲存');
    return true;
  } catch (e) { console.error(e); toast(`儲存失敗：${errText(e)}`, 'error'); return false; }
  finally { t.saving = false; done(); }
}

async function closeTab(t) {
  if (t.dirty) {
    activate(t);
    const r = await native.ask({ message: `要儲存「${t.name}」的變更嗎？`, buttons: ['儲存', '不儲存', '取消'], cancelId: 2 });
    if (r === 2 || (r === 0 && !(await save(t)))) return false;
  }
  const i = tabs.indexOf(t);
  if (i < 0) return true;
  tabs.splice(i, 1);
  if (active === t) { active = null; t.ed.deactivate?.(); activate(tabs[Math.min(i, tabs.length - 1)] ?? null); } else renderTabs();
  t.ed.destroy?.(); t.ed.el.remove();
  return true;
}

function zoomBy(dir) {
  if (!active) return;
  const steps = [0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];
  const z = active.ed.getZoom();
  const n = dir > 0 ? steps.find((s) => s > z + 0.01) : steps.findLast((s) => s < z - 0.01);
  if (n) active.ed.setZoom(n);
}

async function print() {
  if (!active) return;
  const done = busy('正在準備列印…');
  try { await printPdf(await toPdfBytes(active.ed, active.kind)); }
  catch (e) { toast(`無法列印：${errText(e)}`, 'error'); }
  finally { done(); }
}
const openConvert = () => convertDialog({ current: active, openResult: openPath });

async function create(kind) {
  const n = { docx: '文件', xlsx: '活頁簿', pptx: '簡報' }[kind];
  try { await addTab({ bytes: await { docx: newDocx, xlsx: newXlsx, pptx: newPptx }[kind](), name: `${n}${tabs.length + 1}.${kind}`, kind }); }
  catch (e) { console.error(e); toast(errText(e), 'error'); }
}
function newMenu(anchor) {
  menu(anchor, [
    { icon: FileText, label: 'Word 文件', run: () => create('docx') },
    { icon: Sheet, label: 'Excel 活頁簿', run: () => create('xlsx') },
    { icon: Presentation, label: 'PowerPoint 簡報', run: () => create('pptx') }]);
}
function fileMenu() {
  menu(bMenu, [
    { icon: FileText, label: '新增 Word 文件', run: () => create('docx') },
    { icon: Sheet, label: '新增 Excel 活頁簿', run: () => create('xlsx') },
    { icon: Presentation, label: '新增 PowerPoint 簡報', run: () => create('pptx') }, '-',
    { icon: FolderOpen, label: '開啟…', key: 'Ctrl+O', run: openFiles },
    { icon: Save, label: '另存新檔…', key: 'Ctrl+Shift+S', disabled: !active, run: () => save(active, true) },
    { label: '在檔案總管中顯示', disabled: !active?.path, run: () => native.reveal(active.path) }, '-',
    { icon: Repeat2, label: '轉檔…', run: openConvert },
    { icon: Printer, label: '列印…', key: 'Ctrl+P', disabled: !active, run: print }, '-',
    { label: '快速鍵', run: showKeys }]);
}
function showKeys() {
  modal('快速鍵', (close) => ({
    body: h('table.keys', [['開啟', 'Ctrl+O'], ['儲存／另存新檔', 'Ctrl+S／Ctrl+Shift+S'], ['復原／重做', 'Ctrl+Z／Ctrl+Y'], ['尋找', 'Ctrl+F'], ['列印', 'Ctrl+P'], ['放大／縮小／100%', 'Ctrl++／Ctrl+-／Ctrl+0'], ['關閉分頁', 'Ctrl+W'], ['切換分頁', 'Ctrl+Tab'], ['播放投影片', 'F5']]
      .map(([a, b]) => h('tr', h('td', a), h('td', h('kbd', b))))),
    actions: h('button.primary', { type: 'button', onclick: () => close() }, '關閉') }));
}

/* ---------- home ---------- */
const recentBox = h('div.recent');
const bNew = h('button', { type: 'button', onclick: () => newMenu(bNew) }, icon(FilePlus2), '新增文件');
const home = h('section.home', h('div.home-in',
  h('h1', 'PolyRead'), h('p.lead', '開啟、編輯及轉換 PDF、Word、Excel 和 PowerPoint 檔案'),
  h('div.home-actions', h('button.primary', { type: 'button', onclick: openFiles }, icon(FolderOpen), '開啟檔案'), bNew,
    h('button', { type: 'button', onclick: openConvert }, icon(Repeat2), '轉檔')),
  recentBox));
stage.append(home);
async function renderHome() {
  const list = await native.recent();
  recentBox.replaceChildren(h('div.recent-head', h('h2', '最近開啟'), list.length ? h('button.link', { type: 'button', onclick: async () => { await native.removeRecent(null); renderHome(); } }, '清除紀錄') : null),
    ...(list.length ? list.map((r) => {
      const name = r.path.split(/[\\/]/).pop(), k = LEGACY[extOf(name)] || extOf(name);
      return h('div.recent-row', h('button.recent-open', { type: 'button', title: r.path, onclick: () => openPath(r.path) },
        h('span', { className: `badge ${k}` }, icon(KIND[k]?.icon ?? FileText, 18)), h('span.rname', name), h('span.rpath', r.path.slice(0, -name.length - 1)), h('span.rtime', new Date(r.time).toLocaleDateString('zh-TW'))),
      h('button.tabx', { type: 'button', title: '從清單移除', 'aria-label': `從清單移除 ${name}`, onclick: async () => { await native.removeRecent(r.path); renderHome(); } }, icon(X, 14)));
    }) : [h('p.empty', '還沒有開啟過檔案。也可以把檔案拖進這個視窗。')]));
}

/* ---------- global events ---------- */
addEventListener('keydown', (e) => {
  if (document.querySelector('dialog[open]')) return;
  const k = e.key.toLowerCase();
  const stop = () => { e.preventDefault(); e.stopPropagation(); };
  if (e.ctrlKey && !e.altKey) {
    if (k === 'o') { stop(); openFiles(); }
    else if (k === 's') { stop(); save(active, e.shiftKey); }
    else if (k === 'p') { stop(); print(); }
    else if (k === 'w') { stop(); if (active) closeTab(active); }
    else if (k === 'tab' && tabs.length) { stop(); activate(tabs[(tabs.indexOf(active) + (e.shiftKey ? -1 : 1) + tabs.length) % tabs.length]); }
    else if (k === '=' || k === '+') { stop(); zoomBy(1); }
    else if (k === '-') { stop(); zoomBy(-1); }
    else if (k === '0') { stop(); active?.ed.setZoom(1); }
    else if (k === 'f' && active?.ed.find && !active.ed.ownKeys) { stop(); active.ed.find(); }
    else if ((k === 'z' || k === 'y') && active && !active.ed.ownKeys && !e.target.closest?.('input,textarea:not(.idle)')) { stop(); (k === 'y' || e.shiftKey) ? active.ed.redo() : active.ed.undo(); }
    else if (active && !active.ed.ownKeys) active.ed.onKey?.(e);
  } else if (active && !active.ed.ownKeys) active.ed.onKey?.(e);
}, true);
addEventListener('wheel', (e) => {
  if (!e.ctrlKey || !active) return;
  e.preventDefault();
  active.ed.setZoom(clamp(active.ed.getZoom() * (e.deltaY < 0 ? 1.1 : 1 / 1.1), 0.25, 4));
}, { passive: false });
const isFileDrag = (e) => e.dataTransfer?.types.includes('Files');
addEventListener('dragover', (e) => { if (isFileDrag(e)) { e.preventDefault(); e.stopPropagation(); document.body.classList.add('dropping'); } }, true);
addEventListener('dragleave', (e) => { if (!e.relatedTarget) document.body.classList.remove('dropping'); });
addEventListener('drop', async (e) => {
  if (!isFileDrag(e)) return;
  e.preventDefault(); e.stopPropagation(); document.body.classList.remove('dropping');
  const files = [...e.dataTransfer.files];
  for (const p of await Promise.all(files.map((f) => native.pathForDrop(f)))) if (p) await openPath(p);
}, true);
let closing = false;
native.onCloseRequest(async () => {
  if (closing) return;
  closing = true;
  try { for (const t of [...tabs]) if (t.dirty && !(await closeTab(t))) return; native.closeWindow(); } finally { closing = false; }
});
native.onOpenPath(openPath);
const dark = matchMedia('(prefers-color-scheme: dark)');
const syncTheme = () => native.theme(dark.matches);
dark.addEventListener('change', syncTheme); syncTheme();

renderTabs(); refresh(); renderHome();
for (const p of await native.ready()) await openPath(p);
