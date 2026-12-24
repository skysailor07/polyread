import { SquarePlus, Type, Shapes, Image as ImageIcon, PaintBucket, PenLine, Baseline, Bold, Italic, Underline, AlignLeft, AlignCenter, AlignRight, List, ListOrdered, Layers, Trash2, Play, Copy, BringToFront, SendToBack, Square, Circle, Triangle, ArrowRight, Minus, Star, MessageSquare, RectangleHorizontal } from 'lucide';
import { h, icon, btn, sep, select, colorBtn, menu, toast, pickImage, clamp, debounce, findBar } from '../ui.js';
import { kid, kids, path, deep, parseXml, esc, REL } from '../zip.js';
import { EMU } from '../drawing.js';
import { Deck, A, P, readBack, wholeRange, domRange, setDomRange, formatRuns, formatParas, setFill, setFont, setBullet } from './model.js';
import { renderSlide, boxOf, spPrOf, xfrmOf, runStyle } from './render.js';

let clip = null; // shapes copied inside the app: {xml, images}

export default class SlideEditor {
  constructor(ctx) {
    this.ctx = ctx; this.cur = 0; this.zoom = 1; this.undoStack = []; this.redoStack = []; this.sel = null; this.edit = null;
    this.side = h('nav.side', { 'aria-label': '投影片' });
    this.stageEl = h('div.pp-stage');
    this.desk = h('div.desk', { tabIndex: 0 }, this.stageEl);
    this.notes = h('textarea.pp-notes', { placeholder: '備忘稿', 'aria-label': '備忘稿' });
    this.notes.addEventListener('focus', () => { this.notesBefore = this.snap(); });
    this.notes.addEventListener('change', async () => { const s = this.slide; if (await this.deck.setNotes(s, this.notes.value)) this.push(this.notesBefore); else { toast('這份簡報沒有備忘稿母片，無法新增備忘稿', 'error'); this.notes.value = ''; } });
    this.main = h('div.pp-main', { style: { position: 'relative' } }, this.desk, this.notes);
    this.el = h('div', this.side, this.main);
    this.desk.addEventListener('pointerdown', (e) => this.onDown(e));
    this.desk.addEventListener('dblclick', (e) => { const t = this.textAt(e); if (t) this.beginEdit(t, e); });
    this.desk.addEventListener('contextmenu', (e) => { e.preventDefault(); if (this.sel && !this.edit) this.arrange(null, { x: e.clientX, y: e.clientY }); });
    this.observer = new IntersectionObserver((es) => es.forEach((e) => { if (e.isIntersecting) this.drawThumb(e.target); }), { root: this.side, rootMargin: '500px' });
    this.buildToolbar();
  }
  buildToolbar() {
    const run = (fn) => this.format('run', fn), para = (fn) => this.format('para', fn);
    const flag = (k, on = '1', off = '0') => () => { const now = this.style?.[k === 'b' ? 'bold' : k === 'i' ? 'italic' : 'underline']; run((p) => p.setAttribute(k, now ? off : on)); };
    this.bNew = btn(SquarePlus, '新增投影片', () => this.newMenu(), { label: '投影片' });
    this.bShape = btn(Shapes, '插入圖形', () => this.shapeMenu());
    this.bB = btn(Bold, '粗體 (Ctrl+B)', flag('b')); this.bI = btn(Italic, '斜體 (Ctrl+I)', flag('i')); this.bU = btn(Underline, '底線 (Ctrl+U)', flag('u', 'sng', 'none'));
    this.fontSel = select('字型', ['Microsoft JhengHei', 'DFKai-SB', 'PMingLiU', 'Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Segoe UI', 'Consolas'].map((f) => [f, { 'Microsoft JhengHei': '微軟正黑體', 'DFKai-SB': '標楷體', PMingLiU: '新細明體' }[f] || f]), (v) => run((p) => setFont(p, v)));
    this.sizeSel = select('文字大小', [10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 54, 60, 72, 96], (v) => run((p) => p.setAttribute('sz', String(Math.round(v * 100)))), 'num');
    const bArr = btn(Layers, '排列順序與複製', () => this.arrange(bArr));
    this.toolbar = h('div.tools', btn(Play, '從目前投影片播放 (F5)', () => this.present()), this.bNew, sep(), btn(Type, '插入文字方塊', () => this.addText()), this.bShape, btn(ImageIcon, '插入圖片', () => this.addImage()), sep(),
      this.fontSel, this.sizeSel, this.bB, this.bI, this.bU, colorBtn(Baseline, '文字色彩', '#c00000', (c) => run((p) => setFill(p, c))),
      btn(AlignLeft, '靠左對齊', () => para((p) => p.setAttribute('algn', 'l'))), btn(AlignCenter, '置中', () => para((p) => p.setAttribute('algn', 'ctr'))), btn(AlignRight, '靠右對齊', () => para((p) => p.setAttribute('algn', 'r'))),
      btn(List, '項目符號', () => para((p) => setBullet(p, kid(p, 'buChar') ? 'none' : 'char'))), btn(ListOrdered, '編號', () => para((p) => setBullet(p, kid(p, 'buAutoNum') ? 'none' : 'num'))), sep(),
      colorBtn(PaintBucket, '填滿色彩', '#2f5bd0', (c) => this.shapeStyle((pr) => setFill(pr, c)), { none: '無填滿' }), colorBtn(PenLine, '框線色彩', '#404040', (c) => this.shapeStyle((pr) => this.setLine(pr, c)), { none: '無框線' }), bArr, btn(Trash2, '刪除選取的物件 (Delete)', () => this.removeSel()));
  }

  async load(bytes) {
    this.deck = await Deck.open(bytes);
    if (!this.deck.slides.length) { const m = [...this.deck.rels.values()].find((r) => r.type === 'slideMaster')?.target, l = m && [...(await this.deck.pkg.rels(m)).values()].find((r) => r.type === 'slideLayout')?.target; if (!l) throw new Error('簡報裡沒有投影片'); this.deck.slides.push(await this.deck.addSlide(l)); }
    this.deck.number();
    this.fit();
    this.buildSide(); await this.draw();
    this.resize = new ResizeObserver(debounce(() => { if (this.autoFit && !this.el.hidden && this.desk.clientWidth) { this.fit(); this.draw(); } }, 120)); this.resize.observe(this.desk);
  }
  fit() { this.autoFit = true; this.zoom = clamp(Math.min((this.desk.clientWidth - 60) / this.deck.width, (this.desk.clientHeight - 56) / this.deck.height), 0.1, 2); }
  get slide() { return this.deck.slides[this.cur]; }
  async save() { this.endEdit(); if (document.activeElement === this.notes) this.notes.blur(); await new Promise((r) => setTimeout(r)); return this.deck.save(); }
  status() { return this.deck ? `第 ${this.cur + 1} 張，共 ${this.deck.slides.length} 張投影片` : ''; }
  getZoom() { return this.zoom; }
  setZoom(z) { this.autoFit = false; this.zoom = z; this.draw(); this.ctx.refresh(); }
  deactivate() { this.endEdit(); }
  destroy() { this.observer.disconnect(); this.resize?.disconnect(); this.deck?.pkg.dispose(); }

  /* ---------- history: only the slide being changed is copied ---------- */
  snap(slide = this.slide) { return { list: this.deck.slides.slice(), cur: this.cur, slide, doc: slide.doc.cloneNode(true), notes: slide.notes?.cloneNode(true) ?? null, rels: slide.rels }; }
  push(s) { this.undoStack.push(s); if (this.undoStack.length > 100) this.undoStack.shift(); this.redoStack = []; s.slide.touched = true; this.ctx.changed(); this.thumbSoon(s.slide); }
  canUndo() { return this.undoStack.length > 0; }
  canRedo() { return this.redoStack.length > 0; }
  async travel(from, to) {
    this.endEdit(); if (!from.length) return;
    const s = from.pop(); to.push(this.snap(s.slide));
    this.deck.slides = s.list; s.slide.doc = s.doc; if (s.notes) { s.slide.notes = s.notes; s.slide.notesTouched = true; }
    s.slide.touched = true; this.cur = clamp(s.cur, 0, s.list.length - 1); this.sel = null;
    this.deck.number(); this.buildSide(); await this.draw(); this.ctx.changed();
  }
  undo() { return this.travel(this.undoStack, this.redoStack); }
  redo() { return this.travel(this.redoStack, this.undoStack); }

  /* ---------- drawing ---------- */
  async draw() {
    const token = this.token = {}, sl = this.slide, view = await renderSlide(sl, { edit: true });
    if (token !== this.token) return;
    this.view = view; view.style.transform = `scale(${this.zoom})`;
    Object.assign(this.stageEl.style, { width: `${this.deck.width * this.zoom}px`, height: `${this.deck.height * this.zoom}px` });
    this.box = null; this.stageEl.replaceChildren(view); this.drawSel();
    if (document.activeElement !== this.notes) this.notes.value = this.deck.notesText(sl);
    this.ctx.refresh();
  }
  elOf(node) { return [...this.view.querySelectorAll('.sp')].find((e) => e.node === node); }
  drawSel() {
    this.box?.remove(); this.box = null;
    const el = this.sel && this.elOf(this.sel); if (!el) { this.syncStyle(); return; }
    const z = this.zoom, b = boxOf(this.slide, this.sel);
    this.box = h('div.selbox', { style: { left: `${b.x * z}px`, top: `${b.y * z}px`, width: `${b.w * z}px`, height: `${b.h * z}px`, transform: b.rot ? `rotate(${b.rot}deg)` : '' } },
      this.edit ? [] : [['nw', 0, 0], ['n', 0.5, 0], ['ne', 1, 0], ['e', 1, 0.5], ['se', 1, 1], ['s', 0.5, 1], ['sw', 0, 1], ['w', 0, 0.5]].map(([d, x, y]) => h('i', { style: { left: `calc(${x * 100}% - 6px)`, top: `calc(${y * 100}% - 6px)`, cursor: `${{ nw: 'nwse', se: 'nwse', ne: 'nesw', sw: 'nesw', n: 'ns', s: 'ns', e: 'ew', w: 'ew' }[d]}-resize` }, onpointerdown: (e) => this.drag(e, d) })));
    this.stageEl.append(this.box); this.syncStyle();
  }
  /** Shows the first run's formatting in the toolbar. */
  syncStyle() {
    const tx = this.edit || (this.sel && this.elOf(this.sel)?.querySelector('.txb'));
    let s = null;
    if (tx) {
      let sp = tx.querySelector('span[data-r]');
      if (this.edit) { const n = getSelection().anchorNode; sp = (n?.nodeType === 3 ? n.parentElement : n)?.closest?.('span[data-r]') || sp; }
      const cs = getComputedStyle(sp || tx.firstElementChild || tx);
      s = { bold: +cs.fontWeight >= 600, italic: cs.fontStyle === 'italic', underline: cs.textDecorationLine.includes('underline'), size: Math.round(parseFloat(cs.fontSize) * 0.75 * 10) / 10, font: cs.fontFamily.split(',')[0].replace(/"/g, '') };
    }
    this.style = s; this.bB.setOn(s?.bold); this.bI.setOn(s?.italic); this.bU.setOn(s?.underline); this.sizeSel.show(s?.size ?? ''); this.fontSel.show(s?.font ?? '');
  }

  /* ---------- pointer ---------- */
  textAt(e) { const t = e.target.closest?.('.txb'); if (t && this.view.contains(t)) return t; const sp = e.target.closest?.('.sp'); return sp && !sp.classList.contains('locked') ? sp.querySelector(':scope > .txb') || this.ensureBody(sp) : null; }
  ensureBody(el) { // plain shapes may have no text body yet
    const sp = el.node; if (sp?.localName !== 'sp') return null;
    const b = parseXml(`<p:txBody xmlns:p="${P}" xmlns:a="${A}"><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/></a:p></p:txBody>`).documentElement;
    this.pendingBody = this.snap(); sp.append(sp.ownerDocument.importNode(b, true));
    return this.draw().then(() => this.beginEdit(this.elOf(sp).querySelector('.txb'))), null;
  }
  onDown(e) {
    if (e.button === 1) return;
    if (this.edit) { if (this.edit.contains(e.target)) return; this.endEdit(); }
    const top = e.target.closest('.sp[data-top]');
    this.sel = top?.node ?? null; this.drawSel();
    if (top && e.button === 0) this.drag(e, null);
  }
  drag(e, dir) {
    if (e.button) return;
    e.preventDefault(); e.stopPropagation(); this.desk.focus({ preventScroll: true });
    const node = this.sel, b0 = boxOf(this.slide, node), before = this.snap(), z = this.zoom, sx = e.clientX, sy = e.clientY; let moved = false, b = b0;
    const target = this.elOf(node);
    const move = (ev) => {
      let dx = (ev.clientX - sx) / z, dy = (ev.clientY - sy) / z;
      if (!moved && Math.hypot(dx, dy) * z < 3) return; moved = true;
      if (!dir) b = { ...b0, x: b0.x + dx, y: b0.y + dy };
      else {
        const a = (-b0.rot * Math.PI) / 180, rx = dx * Math.cos(a) - dy * Math.sin(a), ry = dx * Math.sin(a) + dy * Math.cos(a);
        let w = b0.w + (dir.includes('e') ? rx : dir.includes('w') ? -rx : 0), hh = b0.h + (dir.includes('s') ? ry : dir.includes('n') ? -ry : 0);
        if (dir.length === 2 && (node.localName === 'pic' || ev.shiftKey) && b0.h && b0.w) { const k = Math.max(w / b0.w, hh / b0.h); w = b0.w * k; hh = b0.h * k; }
        w = Math.max(b0.w ? 4 : 0, w); hh = Math.max(b0.h ? 4 : 0, hh);
        b = { ...b0, w, h: hh, x: dir.includes('w') ? b0.x + b0.w - w : b0.x, y: dir.includes('n') ? b0.y + b0.h - hh : b0.y };
      }
      Object.assign(this.box.style, { left: `${b.x * z}px`, top: `${b.y * z}px`, width: `${b.w * z}px`, height: `${b.h * z}px` });
      if (!dir) { target.style.left = `${b.x}px`; target.style.top = `${b.y}px`; }
    };
    const up = () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); if (moved) { this.setBox(node, b); this.push(before); this.draw(); } };
    addEventListener('pointermove', move); addEventListener('pointerup', up);
  }
  setBox(sp, b) {
    let x = xfrmOf(sp);
    if (!x) { const pr = spPrOf(sp); x = sp.ownerDocument.createElementNS(A, 'a:xfrm'); pr.prepend(x); }
    const put = (n, k1, v1, k2, v2) => { let e = kid(x, n); if (!e) { e = sp.ownerDocument.createElementNS(A, `a:${n}`); n === 'off' ? x.prepend(e) : (kid(x, 'off') || x.lastChild).after(e); } e.setAttribute(k1, String(Math.round(v1 * EMU))); e.setAttribute(k2, String(Math.round(v2 * EMU))); };
    put('off', 'x', b.x, 'y', b.y); put('ext', 'cx', b.w, 'cy', b.h);
  }

  /* ---------- text ---------- */
  beginEdit(tx, e, range) {
    if (!tx) return;
    this.endEdit(); this.edit = tx; this.editBefore = this.pendingBody || this.snap(); this.pendingBody = null;
    this.sel = tx.closest('.sp[data-top]').node;
    tx.classList.remove('placeholder-empty'); tx.closest('.sp').classList.add('editing');
    tx.render(true); tx.contentEditable = 'true'; tx.focus({ preventScroll: true });
    if (range) setDomRange(tx, range);
    else { const c = e && document.caretRangeFromPoint(e.clientX, e.clientY); const s = getSelection(); s.removeAllRanges(); if (c && tx.contains(c.startContainer)) s.addRange(c); else { s.selectAllChildren(tx); s.collapseToEnd(); } }
    tx.addEventListener('paste', (ev) => { ev.preventDefault(); document.execCommand('insertText', false, ev.clipboardData.getData('text/plain')); });
    tx.addEventListener('keyup', () => this.syncStyle()); tx.addEventListener('mouseup', () => this.syncStyle());
    this.drawSel();
  }
  endEdit({ redraw = true } = {}) {
    const tx = this.edit; if (!tx) return false;
    this.edit = null; const changed = readBack(tx);
    if (changed) this.push(this.editBefore);
    tx.contentEditable = 'false'; tx.blur(); tx.closest('.sp').classList.remove('editing');
    if (redraw) this.draw();
    return changed;
  }
  async format(kind, fn) {
    const node = this.sel; if (!node) { toast('請先選取文字或物件'); return; }
    const apply = (body, rg) => (kind === 'run' ? formatRuns(body, rg, fn) : formatParas(body, rg, fn));
    if (this.edit) {
      const { body } = this.edit; let rg = domRange(this.edit) || wholeRange(body);
      const keep = { ...rg };
      this.endEdit({ redraw: false });
      const before = this.snap(), n = kids(body, 'p').length; if (rg.p1 >= n) rg = wholeRange(body);
      apply(body, rg.collapsed ? { p0: rg.p0, o0: 0, p1: rg.p0, o1: Infinity } : rg); this.push(before);
      await this.draw(); const tx = [...this.view.querySelectorAll('.txb')].find((t) => t.body === body); this.beginEdit(tx, null, keep);
    } else {
      const bodies = deep(node, 'txBody'); if (!bodies.length) return;
      const before = this.snap(); bodies.forEach((b) => apply(b, wholeRange(b))); this.push(before); this.draw();
    }
  }
  shapeStyle(fn) {
    if (!this.sel) { toast('請先選取物件'); return; }
    this.endEdit({ redraw: false });
    const list = this.sel.localName === 'grpSp' ? deep(this.sel, 'spPr') : [spPrOf(this.sel)].filter(Boolean); if (!list.length) return;
    const before = this.snap(); list.forEach(fn); this.push(before); this.draw();
  }
  setLine(pr, c) {
    let ln = kid(pr, 'ln');
    if (!ln) { ln = pr.ownerDocument.createElementNS(A, 'a:ln'); const next = kids(pr).find((k) => /^(effectLst|effectDag|scene3d|sp3d|extLst)$/.test(k.localName)); next ? next.before(ln) : pr.append(ln); }
    if (c && !ln.hasAttribute('w')) ln.setAttribute('w', '19050');
    setFill(ln, c);
  }

  /* ---------- inserting and arranging ---------- */
  tree() { return path(this.slide.doc.documentElement, 'cSld', 'spTree'); }
  nextId() { return Math.max(1, ...deep(this.slide.doc, 'cNvPr').map((c) => +c.getAttribute('id') || 0)) + 1; }
  insert(xml, before = this.snap()) {
    const n = this.slide.doc.importNode(parseXml(`<x xmlns:a="${A}" xmlns:p="${P}" xmlns:r="${REL}">${xml}</x>`).documentElement.firstElementChild, true), t = this.tree(), ext = kid(t, 'extLst');
    ext ? ext.before(n) : t.append(n); this.sel = n; this.push(before); return n;
  }
  xf(w, hh) { const n = kids(this.tree()).length % 6 * 12; return `<a:xfrm><a:off x="${Math.round(((this.deck.width - w) / 2 + n) * EMU)}" y="${Math.round(((this.deck.height - hh) / 2 + n) * EMU)}"/><a:ext cx="${Math.round(w * EMU)}" cy="${Math.round(hh * EMU)}"/></a:xfrm>`; }
  async addText() {
    this.endEdit({ redraw: false }); const id = this.nextId();
    const n = this.insert(`<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="文字方塊 ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${this.xf(360, 44)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="zh-TW" sz="2000"/><a:t>文字</a:t></a:r></a:p></p:txBody></p:sp>`);
    await this.draw(); const tx = this.elOf(n).querySelector('.txb'); this.beginEdit(tx); getSelection().selectAllChildren(tx);
  }
  shapeMenu() {
    const add = (prst, w, hh) => { this.endEdit({ redraw: false }); const id = this.nextId(), line = prst === 'line' || prst === 'straightConnector1';
      const ln = `<a:ln w="19050"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>${prst === 'straightConnector1' ? '<a:tailEnd type="triangle"/>' : ''}</a:ln>`;
      this.insert(line ? `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="線條 ${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${this.xf(w, hh)}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${ln}</p:spPr></p:cxnSp>`
        : `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="圖形 ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${this.xf(w, hh)}<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="zh-TW" sz="1800"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:endParaRPr></a:p></p:txBody></p:sp>`); this.draw(); };
    menu(this.bShape, [[Square, '矩形', 'rect', 240, 140], [RectangleHorizontal, '圓角矩形', 'roundRect', 240, 140], [Circle, '橢圓', 'ellipse', 200, 140], [Triangle, '三角形', 'triangle', 180, 150], [ArrowRight, '箭號', 'rightArrow', 220, 110], [Star, '星形', 'star5', 160, 160], [MessageSquare, '對話框', 'wedgeRoundRectCallout', 240, 120], [Minus, '線條', 'line', 260, 0], [ArrowRight, '箭頭線條', 'straightConnector1', 260, 0]].map(([ic, label, p, w, hh]) => ({ icon: ic, label, run: () => add(p, w, hh) })));
  }
  async addImage() {
    const img = await pickImage(); if (!img) return;
    this.endEdit({ redraw: false }); const before = this.snap(), s = this.slide, rid = await this.deck.pkg.addImage(s.part, 'ppt/media', img); s.rels = await this.deck.pkg.rels(s.part);
    const k = Math.min(1, this.deck.width * 0.6 / img.w, this.deck.height * 0.6 / img.h), id = this.nextId();
    this.insert(`<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="圖片 ${id}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${this.xf(img.w * k, img.h * k)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`, before); this.draw();
  }
  removeSel() { if (!this.sel) return; this.endEdit({ redraw: false }); const b = this.snap(); this.sel.remove(); this.sel = null; this.push(b); this.draw(); }
  copy() { if (this.sel) clip = { xml: new XMLSerializer().serializeToString(this.sel), rels: this.slide.rels, deck: this.deck, part: this.slide.part }; }
  async paste() {
    if (!clip) return;
    if (clip.part !== this.slide.part && /graphicFrame/.test(clip.xml) && /r:id=/.test(clip.xml)) { toast('圖表只能在同一張投影片內複製', 'error'); return; }
    const before = this.snap(), s = this.slide; let xml = clip.xml;
    if (clip.part !== s.part) for (const [, id] of xml.matchAll(/r:(?:embed|link)="([^"]+)"/g)) {
      const r = clip.rels.get(id); if (!r || r.external) continue;
      const ext = r.target.split('.').pop(), name = clip.deck === this.deck ? r.target : this.deck.pkg.freeName('ppt/media/image', ext);
      if (clip.deck !== this.deck) { this.deck.pkg.put(name, await clip.deck.pkg.bytes(r.target)); await this.deck.pkg.contentType(`.${ext}`, `image/${ext === 'jpg' ? 'jpeg' : ext === 'svg' ? 'svg+xml' : ext}`); }
      xml = xml.replaceAll(`"${id}"`, `"${await this.deck.pkg.addRel(s.part, 'image', name)}"`);
    }
    s.rels = await this.deck.pkg.rels(s.part);
    let id = this.nextId(); const n = this.insert(xml, before); deep(n, 'cNvPr').forEach((c) => c.setAttribute('id', String(id++)));
    const b = boxOf(s, n); if (b) this.setBox(n, { ...b, x: b.x + 16, y: b.y + 16 }); this.draw();
  }
  order(how) {
    const sp = this.sel, sib = kids(this.tree()).filter((e) => /^(sp|pic|grpSp|graphicFrame|cxnSp|AlternateContent)$/.test(e.localName)), i = sib.indexOf(sp), b = this.snap();
    if (how === 'front') sib.at(-1) !== sp && sib.at(-1).after(sp); else if (how === 'back') sib[0] !== sp && sib[0].before(sp); else if (how === 'up') sib[i + 1]?.after(sp); else sib[i - 1]?.before(sp);
    this.push(b); this.draw();
  }
  arrange(anchor, pos) {
    const no = !this.sel;
    menu(anchor, [{ icon: BringToFront, label: '移到最上層', disabled: no, run: () => this.order('front') }, { label: '上移一層', disabled: no, run: () => this.order('up') }, { label: '下移一層', disabled: no, run: () => this.order('down') }, { icon: SendToBack, label: '移到最下層', disabled: no, run: () => this.order('back') }, '-',
      { icon: Copy, label: '複製', key: 'Ctrl+C', disabled: no, run: () => this.copy() }, { label: '貼上', key: 'Ctrl+V', disabled: !clip, run: () => this.paste() }, { icon: Trash2, label: '刪除', key: 'Delete', danger: true, disabled: no, run: () => this.removeSel() }], pos);
  }

  /* ---------- slides ---------- */
  buildSide() {
    this.observer.disconnect(); const k = 132 / this.deck.width;
    this.side.replaceChildren(...this.deck.slides.map((s, i) => {
      const t = h('div.thumb', { tabIndex: 0, draggable: true, 'aria-label': `投影片 ${i + 1}` }, h('div.mini', { style: { width: '132px', height: `${this.deck.height * k}px`, overflow: 'hidden' } }), h('span', String(i + 1)));
      t.slide = s; t.classList.toggle('on', i === this.cur);
      t.addEventListener('click', () => { this.go(i); t.focus(); });
      t.addEventListener('contextmenu', (e) => { e.preventDefault(); this.go(i); menu(null, [{ icon: SquarePlus, label: '新增投影片', run: () => this.newMenu() }, { icon: Copy, label: '複製投影片', run: () => this.dup() }, '-', { icon: Trash2, label: '刪除投影片', danger: true, disabled: this.deck.slides.length < 2, run: () => this.delSlide() }], { x: e.clientX, y: e.clientY }); });
      t.addEventListener('dragstart', (e) => { this.dragging = i; e.dataTransfer.setData('text/x-slide', '1'); });
      const half = (e) => { const r = t.getBoundingClientRect(); return e.clientY > r.top + r.height / 2; }, mine = (e) => e.dataTransfer.types.includes('text/x-slide');
      t.addEventListener('dragover', (e) => { if (!mine(e)) return; e.preventDefault(); t.classList.toggle('dropafter', half(e)); t.classList.toggle('dropbefore', !half(e)); });
      t.addEventListener('dragleave', () => t.classList.remove('dropafter', 'dropbefore'));
      t.addEventListener('drop', (e) => { if (!mine(e)) return; e.preventDefault(); t.classList.remove('dropafter', 'dropbefore'); let to = i + (half(e) ? 1 : 0); const from = this.dragging; if (to > from) to--; this.change((l) => { l.splice(to, 0, ...l.splice(from, 1)); return to; }); });
      this.observer.observe(t); return t;
    }));
  }
  async drawThumb(t, force) { if (t.done && !force) return; t.done = true; const v = await renderSlide(t.slide); v.style.transform = `scale(${132 / this.deck.width})`; t.querySelector('.mini').replaceChildren(v); }
  thumbSoon(s) { (this.stale ??= new Set()).add(s); this.flush ??= debounce(() => { for (const t of this.side.children) if (this.stale.has(t.slide) && t.done) this.drawThumb(t, true); this.stale.clear(); }, 250); this.flush(); }
  go(i) {
    i = clamp(i, 0, this.deck.slides.length - 1); if (i === this.cur) return;
    this.endEdit({ redraw: false }); if (document.activeElement === this.notes) this.notes.blur();
    this.cur = i; this.sel = null; [...this.side.children].forEach((t, k) => t.classList.toggle('on', k === i)); this.side.children[i]?.scrollIntoView({ block: 'nearest' }); return this.draw();
  }
  change(fn) { this.endEdit({ redraw: false }); const b = this.snap(), l = this.deck.slides.slice(); const c = fn(l); this.deck.slides = l; this.cur = clamp(c, 0, l.length - 1); this.sel = null; this.push(b); this.deck.number(); this.buildSide(); return this.draw(); }
  async newMenu() {
    const parts = this.deck.layouts(this.slide), names = await Promise.all(parts.map((p) => this.deck.layoutName(p)));
    menu(this.bNew, [...parts.map((p, i) => ({ label: names[i], run: async () => { const s = await this.deck.addSlide(p); await this.change((l) => { l.splice(this.cur + 1, 0, s); return this.cur + 1; }); this.side.children[this.cur].scrollIntoView({ block: 'nearest' }); } })), '-', { icon: Copy, label: '複製目前投影片', run: () => this.dup() }, { icon: Trash2, label: '刪除目前投影片', danger: true, disabled: this.deck.slides.length < 2, run: () => this.delSlide() }]);
  }
  async dup() { this.endEdit({ redraw: false }); const s = await this.deck.duplicate(this.slide); return this.change((l) => { l.splice(this.cur + 1, 0, s); return this.cur + 1; }); }
  delSlide() { if (this.deck.slides.length < 2) return; return this.change((l) => { l.splice(this.cur, 1); return Math.min(this.cur, l.length - 1); }); }

  onKey(e) {
    if (this.showing) return;
    if (e.key === 'F5') { e.preventDefault(); this.present(); return; }
    const k = e.key.toLowerCase();
    if (e.ctrlKey && /^[biu]$/.test(k) && this.sel) { e.preventDefault(); e.stopPropagation(); ({ b: this.bB, i: this.bI, u: this.bU })[k].click(); return; }
    if (this.edit) { if (e.key === 'Escape') { e.preventDefault(); this.endEdit(); } return; }
    if (e.target.closest?.('input,textarea,select,.popover')) return;
    const onSide = this.side.contains(document.activeElement);
    if (e.ctrlKey && k === 'c') this.copy(); else if (e.ctrlKey && k === 'v') this.paste(); else if (e.ctrlKey && k === 'x') { this.copy(); this.removeSel(); }
    else if (e.ctrlKey && k === 'd') { e.preventDefault(); if (this.sel) { this.copy(); this.paste(); } else this.dup(); }
    else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); this.sel ? this.removeSel() : onSide && this.delSlide(); }
    else if (e.key === 'Escape') { this.sel = null; this.drawSel(); }
    else if (e.key.startsWith('Arrow') && this.sel) { e.preventDefault(); const d = e.shiftKey ? 10 : 2, b = boxOf(this.slide, this.sel), s = this.snap(); this.setBox(this.sel, { ...b, x: b.x + (k === 'arrowright' ? d : k === 'arrowleft' ? -d : 0), y: b.y + (k === 'arrowdown' ? d : k === 'arrowup' ? -d : 0) }); this.push(s); this.draw(); }
    else if (/^(ArrowDown|ArrowRight|PageDown)$/.test(e.key)) { e.preventDefault(); this.go(this.cur + 1); } else if (/^(ArrowUp|ArrowLeft|PageUp)$/.test(e.key)) { e.preventDefault(); this.go(this.cur - 1); }
  }
  find() {
    this.bar ??= findBar(this.main, (q, step) => {
      if (!q) return [0, 0]; const hits = this.deck.slides.map((s, i) => (deep(s.doc, 'p').some((p) => deep(p, 't').map((t) => t.textContent).join('').toLowerCase().includes(q.toLowerCase())) ? i : -1)).filter((i) => i >= 0);
      if (!hits.length) return [0, 0]; let at = step > 0 ? hits.findIndex((i) => i > this.cur) : step < 0 ? hits.findLastIndex((i) => i < this.cur) : hits.findIndex((i) => i >= this.cur); if (at < 0) at = step < 0 ? hits.length - 1 : 0;
      this.go(hits[at]); return [at + 1, hits.length];
    });
    this.bar.show();
  }
  async present() {
    this.endEdit(); let i = this.cur; const box = h('div.show', { tabIndex: 0 }); this.showing = true;
    const draw = async () => { const s = this.deck.slides[i]; if (!s) { box.replaceChildren(h('p', { style: { color: '#bbb' } }, '播放結束，按任意鍵離開')); return; } const v = await renderSlide(s); v.style.transform = `scale(${Math.min(innerWidth / this.deck.width, innerHeight / this.deck.height)})`; box.replaceChildren(v); };
    const n = this.deck.slides.length, exit = () => { removeEventListener('keydown', key, true); removeEventListener('resize', draw); box.remove(); this.showing = false; window.native.fullscreen(false); this.go(Math.min(i, n - 1)); };
    const step = (d) => { if (i >= n) return exit(); i = clamp(i + d, 0, n); draw(); };
    const key = (e) => { e.preventDefault(); e.stopPropagation(); if (e.key === 'Escape' || e.key === 'F5') exit(); else if (/^(ArrowLeft|ArrowUp|PageUp|Backspace)$/.test(e.key)) { i = Math.min(i, n); if (i > 0) { i--; draw(); } } else if (/^(ArrowRight|ArrowDown|PageDown|Enter| )$/.test(e.key) || i >= n) step(1); };
    box.addEventListener('click', () => step(1)); box.addEventListener('contextmenu', (e) => { e.preventDefault(); if (i > 0) { i--; draw(); } });
    addEventListener('keydown', key, true); addEventListener('resize', draw); document.body.append(box); await window.native.fullscreen(true); draw();
  }
}
