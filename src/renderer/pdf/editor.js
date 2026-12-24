import 'pdfjs-dist/web/pdf_viewer.css';
import { MousePointer2, PenLine, Type, Highlighter, TextCursorInput, Square, Image as ImageIcon, Signature, RotateCw, RotateCcw, Trash2, FilePlus, FileInput, FileOutput, Palette, Bold, ChevronUp, ChevronDown, X, Files } from 'lucide';
import { h, btn, sep, select, colorBtn, menu, toast, prompt, modal, pickImage, debounce, busy, errText } from '../ui.js';
import { openPdf, renderPage, textLines } from './lib.js';
import { flatten, orderPages, PDFDocument, degrees } from './write.js';

const viewerLib = import('pdfjs-dist/web/pdf_viewer.mjs');
const toHex = (r, g, b) => '#' + [r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('');
let uid = 1;

export default class PdfEditor {
  constructor(ctx) {
    this.ctx = ctx;
    this.objs = []; this.undoStack = []; this.redoStack = [];
    this.tool = 'select'; this.color = '#e53935'; this.hlColor = '#fff176'; this.size = 14; this.width = 2; this.bold = false;
    this.selected = null; this.picked = new Set([0]); this.formDirty = false;
    this.side = h('nav.side', { 'aria-label': '頁面縮圖' });
    this.viewerEl = h('div.pdfViewer');
    this.container = h('div.desk', { tabIndex: 0, style: { position: 'absolute', inset: 0 } }, this.viewerEl);
    this.wrap = h('div', { style: { position: 'relative', flex: 1, minWidth: 0 } }, this.container);
    this.el = h('div', this.side, this.wrap);
    this.buildToolbar();
    this.container.addEventListener('mouseup', () => { if (this.tool === 'highlight') this.highlightSelection(); });
    this.container.addEventListener('mousedown', (e) => { if (!e.target.closest('.obj')) this.select(null); });
    this.container.addEventListener('click', (e) => this.onClick(e));
    this.observer = new IntersectionObserver((es) => es.forEach((e) => e.isIntersecting && this.drawThumb(e.target)), { root: this.side, rootMargin: '400px' });
  }

  buildToolbar() {
    const t = (id, ic, title, label) => { const b = btn(ic, title, () => this.setTool(id), { label }); b.dataset.tool = id; return b; };
    this.tools = [t('select', MousePointer2, '選取'), t('edit', TextCursorInput, '修改原有文字：點一行文字來改寫', '改文字'), t('text', Type, '加入文字'),
      t('highlight', Highlighter, '螢光標記：選取文字'), t('ink', PenLine, '手寫'), t('rect', Square, '方框')];
    this.cBtn = colorBtn(Palette, '色彩', this.color, (c) => this.setStyle({ color: c }));
    this.sBtn = select('文字大小', [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72], (v) => this.setStyle({ size: +v }), 'num');
    this.sBtn.show(this.size);
    this.wBtn = select('線條粗細', [[1, '1 pt'], [2, '2 pt'], [3, '3 pt'], [5, '5 pt'], [8, '8 pt']], (v) => this.setStyle({ width: +v }), 'num');
    this.wBtn.show(this.width);
    this.bBtn = btn(Bold, '粗體', () => this.setStyle({ bold: !(this.selected?.type === 'text' ? this.selected.bold : this.bold) }));
    const pages = btn(Files, '頁面操作', () => this.pageMenu(pages), { label: '頁面' });
    this.toolbar = h('div.tools', this.tools, btn(ImageIcon, '插入圖片', () => this.addImage()), btn(Signature, '簽名', () => this.sign()), sep(),
      this.cBtn, this.sBtn, this.bBtn, this.wBtn, sep(), pages);
    this.syncTools();
  }
  setTool(id) {
    if (id !== 'select' && this.blocked()) return;
    this.tool = id;
    if (id === 'highlight') this.highlightSelection();
    this.select(null); this.syncTools();
  }
  syncTools() {
    this.tools.forEach((b) => b.setOn(b.dataset.tool === this.tool));
    this.wrap.classList.toggle('tool-edit', this.tool === 'edit');
    this.viewerEl.querySelectorAll('.ovl').forEach((o) => o.classList.toggle('draw', ['ink', 'rect', 'text'].includes(this.tool)));
    const s = this.selected;
    this.cBtn.querySelector('.colorbar').style.background = s?.color ?? (this.tool === 'highlight' ? this.hlColor : this.color);
    if (s?.size) this.sBtn.show(Math.round(s.size * 10) / 10);
    this.bBtn.setOn(s?.type === 'text' ? s.bold : this.bold);
  }
  setStyle(p) {
    const s = this.selected;
    if (s && Object.keys(p).every((k) => k in s)) { this.commitText(); this.snapshot(); Object.assign(s, p); this.drawObjs(s.page); }
    else if (p.color && this.tool === 'highlight') this.hlColor = p.color;
    else Object.assign(this, p);
    this.syncTools();
  }
  blocked() { if (this.readOnly) toast(this.readOnly, 'error'); return !!this.readOnly; }

  /* ---------- document ---------- */
  async load(bytes) {
    this.bytes = bytes;
    const V = await viewerLib;
    const bus = this.bus = new V.EventBus();
    const link = this.link = new V.PDFLinkService({ eventBus: bus, externalLinkTarget: V.LinkTarget.BLANK });
    this.findCtl = new V.PDFFindController({ eventBus: bus, linkService: link });
    this.viewer = new V.PDFViewer({ container: this.container, viewer: this.viewerEl, eventBus: bus, linkService: link, findController: this.findCtl, annotationEditorMode: -1, textLayerMode: 1 });
    link.setViewer(this.viewer);
    bus.on('pagerendered', ({ pageNumber }) => this.drawObjs(pageNumber - 1));
    bus.on('scalechanging', () => { this.ctx.refresh(); requestAnimationFrame(() => this.drawAll()); });
    bus.on('pagechanging', ({ pageNumber }) => { this.markThumb(pageNumber - 1); this.ctx.refresh(); });
    const count = ({ matchesCount: m }) => { if (this.findInfo) this.findInfo.textContent = m?.total ? `${m.current}/${m.total}` : '沒有結果'; };
    bus.on('updatefindmatchescount', count); bus.on('updatefindcontrolstate', count);
    await this.reload({ first: true });
  }
  async reload({ first = false, keep = null } = {}) {
    const pos = keep ?? { top: this.container.scrollTop, scale: this.viewer.currentScale };
    const task = openPdf(this.bytes, this.password ? { password: this.password } : {});
    task.onPassword = async (update, reason) => {
      const p = await prompt('這份 PDF 有密碼保護', { label: reason === 2 ? '密碼不正確，請再試一次' : '請輸入開啟密碼', type: 'password', ok: '開啟' });
      if (p == null) { this.cancelled = true; task.destroy(); } else { this.password = p; update(p); }
    };
    let pdf;
    try { pdf = await task.promise; }
    catch (e) {
      if (this.cancelled) throw Object.assign(new Error('已取消'), { name: 'Cancelled' });
      throw new Error(e?.name === 'InvalidPDFException' ? '檔案已損壞，或不是有效的 PDF' : errText(e));
    }
    const old = this.pdf;
    this.pdf = pdf;
    this.views = [];
    this.pages = await Promise.all(Array.from({ length: pdf.numPages }, (_, i) => pdf.getPage(i + 1)));
    this.views = this.pages.map((p) => ({ view: p.view, rotate: p.rotate, unit: p.userUnit || 1 }));
    if (first) {
      const { info } = await pdf.getMetadata().catch(() => ({ info: {} }));
      if (info?.EncryptFilterName) this.readOnly = '這份 PDF 受到保護，只能閱讀，無法編輯或儲存';
    }
    pdf.annotationStorage.onSetModified = () => { if (!this.readOnly) { this.formDirty = true; this.ctx.changed(); } };
    this.viewer.setDocument(pdf); this.link.setDocument(pdf);
    await this.viewer.firstPagePromise;
    if (first) {
      this.viewer.currentScaleValue = 'page-width';
      if (this.viewer.currentScale > 1.25) this.viewer.currentScale = 1.25;
    } else { this.viewer.currentScale = pos.scale; await this.viewer.pagesPromise; this.container.scrollTop = pos.top; }
    this.buildThumbs();
    old?.loadingTask.destroy();
    this.ctx.refresh();
  }
  /** Current file bytes including anything typed into form fields. */
  async baseBytes() {
    if (this.formDirty && this.pdf.annotationStorage.size) return this.pdf.saveDocument();
    return this.bytes;
  }
  async save() {
    this.commitText();
    const base = await this.baseBytes();
    return this.objs.length ? flatten(base, this.objs, this.views) : base;
  }
  status() { return this.pdf ? `第 ${this.viewer.currentPageNumber} 頁，共 ${this.pdf.numPages} 頁` : ''; }
  getZoom() { return this.viewer?.currentScale || 1; }
  setZoom(z) { if (this.viewer) this.viewer.currentScale = z; }
  activate() { this.viewer?.update(); }
  deactivate() { this.commitText(); this.closeFind(); }
  destroy() { this.observer.disconnect(); this.viewer?.setDocument(null); this.pdf?.loadingTask.destroy(); }

  /* ---------- history ---------- */
  state() { return { bytes: this.bytes, objs: this.objs.map((o) => ({ ...o })) }; }
  snapshot(state = this.state()) { this.undoStack.push(state); if (this.undoStack.length > 60) this.undoStack.shift(); this.redoStack = []; this.ctx.changed(); }
  canUndo() { return this.undoStack.length > 0; }
  canRedo() { return this.redoStack.length > 0; }
  undo() { this.commitText(); return this.travel(this.undoStack, this.redoStack); }
  redo() { return this.travel(this.redoStack, this.undoStack); }
  async travel(from, to) {
    if (!from.length || this.working) return;
    const s = from.pop(); to.push(this.state());
    const changed = s.bytes !== this.bytes;
    this.ctx.changed();
    this.bytes = s.bytes; this.objs = s.objs; this.selected = null;
    if (changed) { this.working = true; try { await this.reload(); } finally { this.working = false; } } else this.drawAll();
    this.syncTools(); this.ctx.refresh();
  }

  /* ---------- overlay objects ---------- */
  scaleOf(i) { return this.viewer.getPageView(i).viewport.scale; }
  layer(i) {
    const div = this.viewer.getPageView(i)?.div;
    if (!div) return null;
    let o = div.querySelector(':scope > .ovl');
    if (!o) {
      o = h('div.ovl'); o.classList.toggle('draw', ['ink', 'rect', 'text'].includes(this.tool));
      o.addEventListener('pointerdown', (e) => this.onDraw(e, i, o));
      div.append(o);
    }
    return o;
  }
  drawAll() { for (let i = 0; i < this.pdf.numPages; i++) this.drawObjs(i); }
  drawObjs(i) {
    const layer = this.layer(i);
    if (!layer || (this.editing && this.editing.page === i)) return;
    const S = this.scaleOf(i);
    layer.replaceChildren(...this.objs.filter((o) => o.page === i).map((o) => this.view(o, S)));
  }
  view(o, S) {
    const el = h('div', { className: `obj ${o.type}${o === this.selected ? ' selected' : ''}`, dataset: { id: o.id }, style: { left: `${o.x * S}px`, top: `${o.y * S}px` } });
    if (o.w) { el.style.width = `${o.w * S}px`; el.style.height = `${o.h * S}px`; }
    if (o.type === 'text') {
      if (o.cover) el.append(h('div', { style: { position: 'absolute', left: `${(o.cover.x - o.x) * S}px`, top: `${(o.cover.y - o.y) * S}px`, width: `${o.cover.w * S}px`, height: `${o.cover.h * S}px`, background: o.cover.color, zIndex: -1 } }));
      el.append(h('div.tx', { style: { fontSize: `${o.size * S}px`, color: o.color, fontWeight: o.bold ? 700 : 400 } }, o.text));
      el.style.isolation = 'isolate';
      el.addEventListener('dblclick', () => this.editText(o));
    } else if (o.type === 'hl') o.rects.forEach((r) => el.append(h('div', { style: { position: 'absolute', left: `${r.x * S}px`, top: `${r.y * S}px`, width: `${r.w * S}px`, height: `${r.h * S}px`, background: o.color } })));
    else if (o.type === 'image') el.append(h('img', { src: o.src.url, draggable: false, alt: '' }), this.handle(o));
    else if (o.type === 'rect') { Object.assign(el.style, { border: `${o.width * S}px solid ${o.color}`, boxSizing: 'border-box' }); el.append(this.handle(o)); }
    else if (o.type === 'ink') {
      const NS = 'http://www.w3.org/2000/svg', svg = document.createElementNS(NS, 'svg');
      for (const s of o.strokes) {
        const p = document.createElementNS(NS, 'path');
        p.setAttribute('d', s.map((q, k) => `${k ? 'L' : 'M'}${q[0] * S} ${q[1] * S}`).join('') + (s.length === 1 ? 'h.01' : ''));
        for (const [k, v] of Object.entries({ fill: 'none', stroke: o.color, 'stroke-width': o.width * S, 'stroke-linecap': 'round', 'stroke-linejoin': 'round' })) p.setAttribute(k, v);
        svg.append(p);
      }
      el.append(svg);
    }
    el.addEventListener('pointerdown', (e) => this.dragObj(e, o, el));
    return el;
  }
  handle(o) { return h('span.handle', { onpointerdown: (e) => { e.stopPropagation(); this.dragObj(e, o, e.currentTarget.parentElement, true); } }); }
  select(o) {
    if (this.selected === o) return;
    const prev = this.selected;
    this.commitText(); this.selected = o;
    if (prev) this.drawObjs(prev.page);
    if (o) this.drawObjs(o.page);
    this.syncTools();
  }
  dragObj(e, o, el, resize = false) {
    if (this.editing === o || e.button) return;
    e.stopPropagation(); e.preventDefault(); this.container.focus({ preventScroll: true });
    this.select(o);
    const S = this.scaleOf(o.page), before = this.state(), sx = e.clientX, sy = e.clientY, o0 = { ...o };
    let moved = false;
    const move = (ev) => {
      const dx = (ev.clientX - sx) / S, dy = (ev.clientY - sy) / S;
      if (!moved && Math.hypot(dx, dy) * S < 3) return;
      moved = true;
      if (resize) {
        o.w = Math.max(8, o0.w + dx); o.h = o.type === 'image' && !ev.shiftKey ? o.w * o0.h / o0.w : Math.max(8, o0.h + dy);
      } else if (o.type !== 'hl') { o.x = o0.x + dx; o.y = o0.y + dy; }
      this.drawObjs(o.page);
    };
    const up = () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); if (moved && o.type !== 'hl') this.snapshot(before); };
    addEventListener('pointermove', move); addEventListener('pointerup', up);
  }
  add(o) { this.snapshot(); o.id = uid++; this.objs.push(o); return o; }
  remove(o) { this.snapshot(); this.objs = this.objs.filter((x) => x !== o); this.selected = null; this.drawObjs(o.page); this.syncTools(); }

  onDraw(e, i, layer) {
    if (e.button || e.target !== layer) return;
    const S = this.scaleOf(i), r = layer.getBoundingClientRect(), at = (ev) => [(ev.clientX - r.left) / S, (ev.clientY - r.top) / S];
    const [x, y] = at(e);
    e.preventDefault();
    if (this.tool === 'text') {
      if (this.editing) { this.commitText(); return; }
      const o = this.add({ type: 'text', page: i, x, y: y - this.size * 0.6, text: '', size: this.size, color: this.color, bold: this.bold });
      this.selected = o; this.drawObjs(i); this.editText(o, true); return;
    }
    const before = this.state();
    const o = this.tool === 'ink' ? { type: 'ink', page: i, x: 0, y: 0, w: 0, h: 0, strokes: [[[x, y]]], color: this.color, width: this.width }
      : { type: 'rect', page: i, x, y, w: 1, h: 1, color: this.color, width: this.width };
    o.id = uid++; this.objs.push(o);
    const move = (ev) => {
      const pts = ev.getCoalescedEvents?.().map(at) ?? [];
      if (!pts.length) pts.push(at(ev));
      if (o.type === 'ink') o.strokes[0].push(...pts);
      else { const [a, b] = pts.at(-1); Object.assign(o, { x: Math.min(a, x), y: Math.min(b, y), w: Math.max(1, Math.abs(a - x)), h: Math.max(1, Math.abs(b - y)) }); }
      this.drawObjs(i);
    };
    const up = () => {
      removeEventListener('pointermove', move); removeEventListener('pointerup', up);
      if (o.type === 'rect' && o.w < 4 && o.h < 4) { this.objs.pop(); this.drawObjs(i); return; }
      if (o.type === 'ink') { // normalise so the object has a real bounding box to grab
        const xs = o.strokes[0].map((p) => p[0]), ys = o.strokes[0].map((p) => p[1]);
        const nx = Math.min(...xs), ny = Math.min(...ys);
        Object.assign(o, { x: nx, y: ny, w: Math.max(4, Math.max(...xs) - nx), h: Math.max(4, Math.max(...ys) - ny), strokes: [o.strokes[0].map((p) => [p[0] - nx, p[1] - ny])] });
      }
      this.snapshot(before); this.drawObjs(i);
    };
    addEventListener('pointermove', move); addEventListener('pointerup', up);
  }

  editText(o, fresh = false) {
    if (this.blocked()) return;
    this.commitText();
    this.selected = o; this.drawObjs(o.page);
    const tx = this.layer(o.page).querySelector(`[data-id="${o.id}"] .tx`);
    if (!tx) return;
    this.editing = o; this.editFresh = fresh; this.editEl = tx;
    tx.contentEditable = 'plaintext-only'; tx.focus();
    getSelection().selectAllChildren(tx);
    if (!o.text) getSelection().collapseToEnd();
    tx.addEventListener('pointerdown', (e) => e.stopPropagation());
    tx.addEventListener('keydown', (e) => { if (e.key === 'Escape') { e.preventDefault(); this.commitText(); } });
    tx.addEventListener('blur', () => this.commitText());
  }
  commitText() {
    const o = this.editing;
    if (!o) return;
    const text = this.editEl.innerText.replace(/\r/g, '').replace(/\n$/, '');
    this.editing = null;
    const drop = () => { this.objs = this.objs.filter((x) => x !== o); if (this.selected === o) this.selected = null; };
    if (this.editFresh) {
      if (o.cover ? text === o.text : !text.trim()) { drop(); this.undoStack.pop(); this.ctx.refresh(); } else o.text = text;
    } else if (text !== o.text) { this.snapshot(); if (!text.trim() && !o.cover) drop(); else o.text = text; }
    this.drawObjs(o.page); this.syncTools();
  }
  async onClick(e) {
    if (this.tool !== 'edit' || e.target.closest('.obj')) return;
    const pageDiv = e.target.closest('.page');
    if (!pageDiv) return;
    const i = pageDiv.dataset.pageNumber - 1, layer = this.layer(i), S = this.scaleOf(i), r = layer.getBoundingClientRect();
    const x = (e.clientX - r.left) / S, y = (e.clientY - r.top) / S;
    const line = (await textLines(this.pages[i])).find((l) => x >= l.x - 2 && x <= l.x + l.w + 2 && y >= l.y - 1 && y <= l.y + l.h + 1);
    if (!line) { toast('這裡沒有可修改的文字（掃描的頁面是圖片，無法改字）'); return; }
    const cover = { x: line.x - 1, y: line.y, w: line.w + 2, h: line.h };
    const c = await this.sample(i, cover);
    cover.color = c.bg;
    const bold = /bold|black|heavy/i.test(this.fontName(i, line.font));
    const o = this.add({ type: 'text', page: i, x: line.x, y: line.base - line.size * 1.03, text: line.str, size: line.size, color: c.fg, bold, cover });
    this.selected = o; this.drawObjs(i); this.editText(o, true); this.syncTools();
  }
  fontName(i, id) { try { return this.pages[i].commonObjs.get(id)?.name ?? ''; } catch { return ''; } }
  /** Finds the paper colour behind a line and the colour of its glyphs. */
  async sample(i, box) {
    const k = 3, cv = document.createElement('canvas');
    cv.width = Math.min(1500, Math.ceil(box.w * k)); cv.height = Math.max(4, Math.ceil(box.h * k));
    const vp = this.pages[i].getViewport({ scale: k, offsetX: -box.x * k, offsetY: -box.y * k });
    await this.pages[i].render({ canvas: cv, viewport: vp, background: '#fff' }).promise;
    const d = cv.getContext('2d').getImageData(0, 0, cv.width, cv.height).data, n = new Map();
    for (let p = 0; p < d.length; p += 4) { const key = (d[p] << 16) | (d[p + 1] << 8) | d[p + 2]; n.set(key, (n.get(key) || 0) + 1); }
    const rgb = (v) => [v >> 16, (v >> 8) & 255, v & 255], sorted = [...n].sort((a, b) => b[1] - a[1]), bg = rgb(sorted[0][0]);
    let fg = [0, 0, 0], best = 0;
    for (const [v, c] of sorted.slice(0, 60)) { const q = rgb(v), dist = Math.hypot(q[0] - bg[0], q[1] - bg[1], q[2] - bg[2]); if (dist > 60 && dist * Math.sqrt(c) > best) { best = dist * Math.sqrt(c); fg = q; } }
    return { bg: toHex(...bg), fg: toHex(...fg) };
  }
  highlightSelection() {
    const sel = getSelection();
    if (!sel.rangeCount || sel.isCollapsed || !this.viewerEl.contains(sel.anchorNode) || this.readOnly) return;
    const range = sel.getRangeAt(0), found = [];
    this.viewerEl.querySelectorAll('.page').forEach((div) => {
      const tl = div.querySelector('.textLayer');
      if (!tl || !range.intersectsNode(tl)) return;
      const i = div.dataset.pageNumber - 1, S = this.scaleOf(i), o = this.layer(i).getBoundingClientRect(), rects = [];
      const walk = document.createTreeWalker(tl, NodeFilter.SHOW_TEXT);
      while (walk.nextNode()) {
        const n = walk.currentNode;
        if (!range.intersectsNode(n) || !n.data.trim()) continue;
        const q = document.createRange(); q.selectNodeContents(n);
        if (n === range.startContainer) q.setStart(n, range.startOffset);
        if (n === range.endContainer) q.setEnd(n, range.endOffset);
        for (const b of q.getClientRects()) if (b.width > 0.5) rects.push({ x: (b.left - o.left) / S, y: (b.top - o.top) / S, w: b.width / S, h: b.height / S });
      }
      const lines = [];
      for (const r of rects) {
        const l = lines.find((m) => Math.abs(m.y - r.y) < r.h * 0.4 && r.x <= m.x + m.w + r.h && r.x + r.w >= m.x - r.h);
        if (l) { const x2 = Math.max(l.x + l.w, r.x + r.w); l.x = Math.min(l.x, r.x); l.w = x2 - l.x; } else lines.push({ ...r });
      }
      if (lines.length) found.push([i, lines]);
    });
    if (!found.length) return;
    const before = this.state();
    for (const [i, rects] of found) {
      const x = Math.min(...rects.map((r) => r.x)), y = Math.min(...rects.map((r) => r.y));
      this.objs.push({ id: uid++, type: 'hl', page: i, x, y, w: Math.max(...rects.map((r) => r.x + r.w)) - x, h: Math.max(...rects.map((r) => r.y + r.h)) - y, rects: rects.map((r) => ({ ...r, x: r.x - x, y: r.y - y })), color: this.hlColor });
      this.drawObjs(i);
    }
    this.snapshot(before); sel.removeAllRanges();
  }
  place(img, width) {
    const i = this.viewer.currentPageNumber - 1, S = this.scaleOf(i), r = this.layer(i).getBoundingClientRect(), c = this.container.getBoundingClientRect();
    const w = Math.min(width, r.width / S * 0.6), hh = w * img.h / img.w;
    const mid = Math.min(Math.max((c.top + c.height / 2 - r.top) / S, hh / 2), r.height / S - hh / 2);
    this.setTool('select');
    const o = this.add({ type: 'image', page: i, x: (r.width / S - w) / 2, y: mid - hh / 2, w, h: hh, src: img });
    this.select(o);
  }
  async addImage() { if (this.blocked()) return; const img = await pickImage(); if (img) this.place(img, img.w * 0.75); }
  async sign() {
    if (this.blocked()) return;
    const cv = h('canvas', { width: 1100, height: 400, style: { width: '550px', height: '200px', maxWidth: '100%', background: '#fff', border: '1px solid var(--line)', borderRadius: '7px', touchAction: 'none', cursor: 'crosshair' } });
    const g = cv.getContext('2d'); let ink = false;
    Object.assign(g, { lineWidth: 6, lineCap: 'round', lineJoin: 'round', strokeStyle: '#14213d' });
    cv.onpointerdown = (e) => { cv.setPointerCapture(e.pointerId); const k = cv.width / cv.offsetWidth; g.beginPath(); g.moveTo(e.offsetX * k, e.offsetY * k); cv.onpointermove = (m) => { ink = true; g.lineTo(m.offsetX * k, m.offsetY * k); g.stroke(); }; };
    cv.onpointerup = () => { cv.onpointermove = null; };
    const ok = await modal('簽名', (close) => ({ body: [h('p.hint', '用滑鼠或觸控筆在框內簽名'), cv], actions: [h('button', { type: 'button', onclick: () => { g.clearRect(0, 0, cv.width, cv.height); ink = false; } }, '清除'), h('button', { type: 'button', onclick: () => close() }, '取消'), h('button.primary', { type: 'button', onclick: () => close(ink) }, '放到頁面')] }), { wide: true });
    if (!ok) return;
    const d = g.getImageData(0, 0, cv.width, cv.height).data; let a = cv.width, b = cv.height, c = 0, e = 0;
    for (let y = 0; y < cv.height; y++) for (let x = 0; x < cv.width; x++) if (d[(y * cv.width + x) * 4 + 3]) { a = Math.min(a, x); c = Math.max(c, x); b = Math.min(b, y); e = Math.max(e, y); }
    const out = h('canvas', { width: c - a + 1, height: e - b + 1 }); out.getContext('2d').drawImage(cv, -a, -b);
    const blob = await new Promise((r) => out.toBlob(r)), bytes = new Uint8Array(await blob.arrayBuffer());
    this.place({ bytes, type: 'image/png', url: URL.createObjectURL(blob), w: out.width, h: out.height }, 160);
  }
  onKey(e) {
    if (this.editing || e.target.closest?.('input,textarea,select')) return;
    if ((e.key === 'Delete' || e.key === 'Backspace') && this.selected) { e.preventDefault(); this.remove(this.selected); }
    else if (e.key === 'Delete' && this.side.contains(document.activeElement)) { e.preventDefault(); this.deletePages(); }
    else if (e.key === 'Escape') { this.select(null); this.setTool('select'); this.closeFind(); }
  }

  /* ---------- thumbnails and page operations ---------- */
  buildThumbs() {
    this.observer.disconnect();
    this.picked = new Set([...this.picked].filter((i) => i < this.pdf.numPages)); if (!this.picked.size) this.picked.add(0);
    this.side.replaceChildren(...this.pages.map((p, i) => {
      const vp = p.getViewport({ scale: 1 }), k = Math.min(132 / vp.width, 180 / vp.height);
      const t = h('div.thumb', { tabIndex: 0, draggable: true, dataset: { i }, 'aria-label': `第 ${i + 1} 頁` }, h('canvas', { width: 1, height: 1, style: { width: `${vp.width * k}px`, height: `${vp.height * k}px` } }), h('span', String(i + 1)));
      t.addEventListener('click', (e) => {
        if (e.ctrlKey) this.picked.has(i) && this.picked.size > 1 ? this.picked.delete(i) : this.picked.add(i);
        else if (e.shiftKey) { const a = this.viewer.currentPageNumber - 1; this.picked = new Set(); for (let q = Math.min(a, i); q <= Math.max(a, i); q++) this.picked.add(q); } else this.picked = new Set([i]);
        if (!e.shiftKey) this.viewer.currentPageNumber = i + 1;
        this.markThumb(this.viewer.currentPageNumber - 1, true);
      });
      t.addEventListener('contextmenu', (e) => { e.preventDefault(); if (!this.picked.has(i)) { this.picked = new Set([i]); this.markThumb(i, true); } this.pageMenu(null, { x: e.clientX, y: e.clientY }); });
      t.addEventListener('dragstart', (e) => { if (!this.picked.has(i)) this.picked = new Set([i]); e.dataTransfer.setData('text/x-page', '1'); e.dataTransfer.effectAllowed = 'move'; });
      const half = (e) => { const r = t.getBoundingClientRect(); return e.clientY > r.top + r.height / 2; };
      t.addEventListener('dragover', (e) => { if (!e.dataTransfer.types.includes('text/x-page')) return; e.preventDefault(); t.classList.toggle('dropafter', half(e)); t.classList.toggle('dropbefore', !half(e)); });
      t.addEventListener('dragleave', () => t.classList.remove('dropafter', 'dropbefore'));
      t.addEventListener('drop', (e) => { if (!e.dataTransfer.types.includes('text/x-page')) return; e.preventDefault(); t.classList.remove('dropafter', 'dropbefore'); this.movePages(i + (half(e) ? 1 : 0)); });
      this.observer.observe(t);
      return t;
    }));
    this.markThumb(this.viewer.currentPageNumber - 1, true);
  }
  markThumb(i, keep) {
    if (!keep && this.picked.size <= 1) this.picked = new Set([i]);
    [...this.side.children].forEach((t, k) => { t.classList.toggle('on', k === i); t.classList.toggle('sel2', this.picked.size > 1 && this.picked.has(k)); });
    this.side.children[i]?.scrollIntoView({ block: 'nearest' });
  }
  async drawThumb(t) {
    if (t.done) return; t.done = true;
    const p = this.pages[t.dataset.i], vp = p.getViewport({ scale: 1 });
    try { const c = await renderPage(p, Math.min(132 / vp.width, 180 / vp.height) * devicePixelRatio); const old = t.querySelector('canvas'); c.style.cssText = old.style.cssText; old.replaceWith(c); } catch { t.done = false; }
  }
  pageMenu(anchor, pos) {
    const n = this.picked.size, w = n > 1 ? `選取的 ${n} 頁` : '這一頁';
    menu(anchor, [
      { icon: RotateCw, label: `向右旋轉${w}`, run: () => this.rotate(90) }, { icon: RotateCcw, label: `向左旋轉${w}`, run: () => this.rotate(270) },
      { label: '上移', icon: ChevronUp, disabled: this.picked.has(0), run: () => this.movePages(Math.min(...this.picked) - 1) },
      { label: '下移', icon: ChevronDown, disabled: this.picked.has(this.pdf.numPages - 1), run: () => this.movePages(Math.max(...this.picked) + 2) }, '-',
      { icon: FilePlus, label: '在後面插入空白頁', run: () => this.insertBlank() }, { icon: FileInput, label: '插入另一份 PDF…', run: () => this.insertPdf() },
      { icon: FileOutput, label: `將${w}另存成 PDF…`, run: () => this.extract() }, '-',
      { icon: Trash2, label: `刪除${w}`, danger: true, disabled: n >= this.pdf.numPages, run: () => this.deletePages() }], pos);
  }
  /** Runs a page-level change through pdf-lib. fn returns, for every new page, its old index (or null). */
  async pageOp(fn, { bake = null } = {}) {
    if (this.blocked() || this.working) return;
    this.commitText(); this.working = true;
    const done = busy('正在處理頁面…');
    try {
      const before = this.state(), keep = { top: this.container.scrollTop, scale: this.viewer.currentScale };
      let base = await this.baseBytes(), objs = this.objs;
      if (bake) { const b = objs.filter((o) => bake.has(o.page)); if (b.length) base = await flatten(base, b, this.views); objs = objs.filter((o) => !bake.has(o.page)); }
      const doc = await PDFDocument.load(base, { updateMetadata: false });
      const map = await fn(doc);
      if (!map) return;
      const bytes = await doc.save();
      this.bytes = bytes; this.formDirty = false; this.selected = null;
      this.objs = objs.map((o) => ({ ...o, page: map.indexOf(o.page) })).filter((o) => o.page >= 0);
      this.snapshot(before);
      await this.reload({ keep });
    } catch (e) { console.error(e); toast(`無法完成：${errText(e)}`, 'error'); }
    finally { this.working = false; done(); }
  }
  get order() { return this.pages.map((_, i) => i); }
  rotate(a) {
    const set = new Set(this.picked);
    return this.pageOp((doc) => { for (const i of set) { const p = doc.getPage(i); p.setRotation(degrees((p.getRotation().angle + a) % 360)); } return this.order; }, { bake: set });
  }
  deletePages() {
    if (this.picked.size >= this.pdf.numPages) { toast('至少要保留一頁', 'error'); return; }
    return this.pageOp((doc) => { [...this.picked].sort((a, b) => b - a).forEach((i) => doc.removePage(i)); const m = this.order.filter((i) => !this.picked.has(i)); this.picked = new Set([Math.min(Math.min(...this.picked), m.length - 1)]); return m; });
  }
  movePages(to) {
    const sel = [...this.picked].sort((a, b) => a - b), rest = this.order.filter((i) => !this.picked.has(i));
    const at = rest.filter((i) => i < to).length, next = [...rest.slice(0, at), ...sel, ...rest.slice(at)];
    if (next.every((v, i) => v === i)) return;
    return this.pageOp((doc) => {
      orderPages(doc, next);
      this.picked = new Set(sel.map((_, k) => at + k));
      return next;
    });
  }
  insertBlank() {
    const at = Math.max(...this.picked) + 1;
    return this.pageOp((doc) => { const { width, height } = doc.getPage(at - 1).getSize(); doc.insertPage(at, [width, height]); const m = this.order; m.splice(at, 0, null); return m; });
  }
  async insertPdf() {
    if (this.blocked()) return;
    const [path] = await window.native.openDialog(['pdf']);
    if (!path) return;
    const { bytes } = await window.native.read(path), at = Math.max(...this.picked) + 1;
    return this.pageOp(async (doc) => {
      let src; try { src = await PDFDocument.load(bytes); } catch { throw new Error('這份 PDF 受到保護或已損壞，無法插入'); }
      const pages = await doc.copyPages(src, src.getPageIndices());
      pages.forEach((p, k) => doc.insertPage(at + k, p));
      const m = this.order; m.splice(at, 0, ...pages.map(() => null)); return m;
    });
  }
  async extract() {
    if (this.blocked()) return;
    const sel = [...this.picked].sort((a, b) => a - b);
    const path = await window.native.saveDialog(this.ctx.name().replace(/\.pdf$/i, `_第${sel.map((i) => i + 1).slice(0, 3).join('_')}頁.pdf`), 'pdf');
    if (!path) return;
    try {
      const src = await PDFDocument.load(await this.save()), out = await PDFDocument.create();
      (await out.copyPages(src, sel)).forEach((p) => out.addPage(p));
      await window.native.write(path, await out.save()); toast('已另存選取的頁面');
    } catch (e) { toast(`無法另存：${errText(e)}`, 'error'); }
  }

  /* ---------- find ---------- */
  find() {
    if (!this.findBar) {
      const go = (type, prev = false) => this.bus.dispatch('find', { source: this, type, query: this.findIn.value, caseSensitive: false, entireWord: false, highlightAll: true, findPrevious: prev, matchDiacritics: false });
      this.findIn = h('input', { placeholder: '在文件中尋找', 'aria-label': '在文件中尋找', oninput: debounce(() => go(''), 200), onkeydown: (e) => { if (e.key === 'Enter') go('again', e.shiftKey); if (e.key === 'Escape') this.closeFind(); } });
      this.findInfo = h('span');
      this.findBar = h('div.findbar', this.findIn, this.findInfo, btn(ChevronUp, '上一個', () => go('again', true)), btn(ChevronDown, '下一個', () => go('again')), btn(X, '關閉', () => this.closeFind()));
      this.wrap.append(this.findBar);
    }
    this.findBar.hidden = false; this.findIn.focus(); this.findIn.select();
  }
  closeFind() { if (this.findBar && !this.findBar.hidden) { this.findBar.hidden = true; this.bus.dispatch('findbarclose', { source: this }); } }
}
