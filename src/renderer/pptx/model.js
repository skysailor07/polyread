import { Package, kid, kids, path, deep, parseXml, esc, REL, JSZip, serialize } from '../zip.js';
import { parseTheme, EMU } from '../drawing.js';

export const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const NS = `xmlns:a="${A}" xmlns:r="${REL}" xmlns:p="${P}"`;
const CT = 'application/vnd.openxmlformats-officedocument.presentationml.';

export class Deck {
  static async open(bytes) {
    const d = new Deck(), pkg = d.pkg = await Package.open(bytes);
    const main = [...(await pkg.rels('')).values()].find((r) => r.type === 'officeDocument')?.target || 'ppt/presentation.xml';
    d.main = main; d.doc = await pkg.xml(main);
    if (!d.doc) throw new Error('不是有效的 PowerPoint 檔案');
    const root = d.doc.documentElement, size = kid(root, 'sldSz');
    d.width = (+size?.getAttribute('cx') || 9144000) / EMU; d.height = (+size?.getAttribute('cy') || 6858000) / EMU;
    d.defaults = kid(root, 'defaultTextStyle');
    d.rels = await pkg.rels(main); d.sheets = new Map(); d.themes = new Map();
    const ts = [...d.rels.values()].find((r) => r.type === 'tableStyles'), tdoc = ts && await pkg.xml(ts.target);
    d.tableStyles = new Map(kids(tdoc?.documentElement).map((s) => [s.getAttribute('styleId'), s]));
    d.slides = [];
    for (const s of kids(kid(root, 'sldIdLst'))) {
      const rid = s.getAttributeNS(REL, 'id'), part = d.rels.get(rid)?.target;
      if (part && pkg.has(part)) d.slides.push(await d.slide(part, s.getAttribute('id'), rid));
    }
    d.original = d.slides.slice();
    return d;
  }
  async sheet(part) {
    if (!this.sheets.has(part)) this.sheets.set(part, { part, doc: await this.pkg.xml(part), rels: await this.pkg.rels(part) });
    return this.sheets.get(part);
  }
  async slide(part, id, rid) {
    const s = { pres: this, part, id, rid, doc: await this.pkg.xml(part), rels: await this.pkg.rels(part), touched: false };
    const target = (rels, t) => [...rels.values()].find((r) => r.type === t)?.target;
    const lp = target(s.rels, 'slideLayout');
    s.layout = lp && await this.sheet(lp); if (s.layout) s.layout.isLayout = true;
    const mp = s.layout && target(s.layout.rels, 'slideMaster'); s.master = mp && await this.sheet(mp);
    const tp = s.master && target(s.master.rels, 'theme');
    if (!this.themes.has(tp)) this.themes.set(tp, parseTheme(tp && await this.pkg.xml(tp)));
    s.theme = this.themes.get(tp);
    const cm = kid(s.master?.doc.documentElement, 'clrMap'), ov = path(s.doc.documentElement, 'clrMapOvr', 'overrideClrMapping') || path(s.layout?.doc.documentElement, 'clrMapOvr', 'overrideClrMapping');
    s.map = Object.fromEntries([...((ov || cm)?.attributes ?? [])].map((a) => [a.name, a.value]));
    const np = target(s.rels, 'notesSlide'); s.notesPart = np; s.notes = np ? await this.pkg.xml(np) : null;
    return s;
  }
  number() { this.slides.forEach((s, i) => { s.number = i + 1; }); }
  layouts(slide) {
    const m = slide.master; if (!m) return [];
    return kids(kid(m.doc.documentElement, 'sldLayoutIdLst')).map((l) => m.rels.get(l.getAttributeNS(REL, 'id'))?.target).filter(Boolean);
  }
  async layoutName(part) { return path((await this.sheet(part)).doc.documentElement, 'cSld')?.getAttribute('name') || part.split('/').pop(); }
  /** New ids must not collide with any slide the file ever had, including ones only held for undo. */
  async register(doc) {
    const part = this.pkg.freeName('ppt/slides/slide', 'xml');
    this.pkg.setXml(part, doc); await this.pkg.contentType(part, `${CT}slide+xml`);
    const rid = await this.pkg.addRel(this.main, 'slide', part);
    this.nextId = Math.max(this.nextId || 256, ...this.slides.concat(this.original).map((s) => +s.id + 1));
    return { part, rid, id: String(this.nextId++) };
  }
  async addSlide(layoutPart) {
    const layout = await this.sheet(layoutPart);
    let n = 1;
    const sps = deep(layout.doc, 'ph').filter((p) => !/^(dt|ftr|sldNum)$/.test(p.getAttribute('type'))).map((p) => {
      const name = p.closest('sp') && kid(p.closest('sp').children[0], 'cNvPr')?.getAttribute('name'); n++;
      if (!name && !p.closest('sp')) return '';
      const attrs = ['type', 'orient', 'sz', 'idx'].filter((k) => p.hasAttribute(k)).map((k) => `${k}="${esc(p.getAttribute(k))}"`).join(' ');
      return `<p:sp><p:nvSpPr><p:cNvPr id="${n}" name="${esc(name || '')}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${attrs}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-TW"/></a:p></p:txBody></p:sp>`;
    }).join('');
    const doc = parseXml(`<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${sps}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
    const r = await this.register(doc);
    await this.pkg.addRel(r.part, 'slideLayout', layoutPart);
    return Object.assign(await this.slide(r.part, r.id, r.rid), { touched: true });
  }
  async duplicate(src) {
    const doc = src.doc.cloneNode(true), r = await this.register(doc), relDoc = await this.pkg.xml(Package.relsName(src.part));
    if (relDoc) {
      const copy = relDoc.cloneNode(true);
      for (const rel of kids(copy.documentElement)) {
        const type = rel.getAttribute('Type').split('/').pop(), ext = rel.getAttribute('TargetMode') === 'External';
        if (/^(notesSlide|comments)$/.test(type)) { rel.remove(); continue; }
        if (ext) continue;
        const t = Package.resolve(src.part, rel.getAttribute('Target'));
        rel.setAttribute('Target', `/${type === 'chart' ? await this.copyPart(t) : t}`);
      }
      this.pkg.setXml(Package.relsName(r.part), copy);
    }
    return Object.assign(await this.slide(r.part, r.id, r.rid), { touched: true });
  }
  /** Charts own an embedded workbook; two slides must not share one. */
  async copyPart(part) {
    const [, stem, ext] = /^(.*?)\d*\.(\w+)$/.exec(part), name = this.pkg.freeName(stem, ext);
    this.pkg.put(name, await this.pkg.bytes(part));
    const ct = await this.pkg.xml('[Content_Types].xml'), o = kids(ct.documentElement, 'Override').find((x) => x.getAttribute('PartName') === `/${part}`);
    if (o) await this.pkg.contentType(name, o.getAttribute('ContentType'));
    const rels = await this.pkg.xml(Package.relsName(part));
    if (rels) {
      const c = rels.cloneNode(true);
      for (const r of kids(c.documentElement)) if (r.getAttribute('TargetMode') !== 'External') { const t = Package.resolve(part, r.getAttribute('Target')); r.setAttribute('Target', `/${await this.copyPart(t)}`); }
      this.pkg.setXml(Package.relsName(name), c);
    }
    return name;
  }
  notesText(s) { const b = this.notesBody(s); return b ? kids(b, 'p').map((p) => deep(p, 't').map((t) => t.textContent).join('')).join('\n') : ''; }
  notesBody(s) { if (!s.notes) return null; const ph = deep(s.notes, 'ph').find((p) => p.getAttribute('type') === 'body'); return ph && kid(ph.closest('sp'), 'txBody'); }
  async setNotes(s, text) {
    if (!s.notes) {
      const master = [...this.rels.values()].find((r) => r.type === 'notesMaster')?.target;
      if (!master) return false;
      const part = this.pkg.freeName('ppt/notesSlides/notesSlide', 'xml');
      s.notes = parseXml(`<p:notes ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`);
      this.pkg.setXml(part, s.notes); s.notesPart = part;
      await this.pkg.contentType(part, `${CT}notesSlide+xml`);
      await this.pkg.addRel(part, 'notesMaster', master); await this.pkg.addRel(part, 'slide', s.part); await this.pkg.addRel(s.part, 'notesSlide', part);
      s.rels = await this.pkg.rels(s.part);
    }
    const b = this.notesBody(s); if (!b) return false;
    kids(b, 'p').forEach((p) => p.remove());
    for (const line of text.split('\n')) { const p = b.ownerDocument.createElementNS(A, 'a:p'); if (line) { const r = b.ownerDocument.createElementNS(A, 'a:r'), t = b.ownerDocument.createElementNS(A, 'a:t'); t.textContent = line; r.append(t); p.append(r); } b.append(p); }
    s.notesTouched = true;
    return true;
  }
  /** Writes a fresh package. Removed slides (and their notes) are left out; the live package keeps them for undo. */
  async save() {
    const { pkg } = this, over = new Map(), skip = new Set();
    for (const n of pkg.dirty) over.set(n, pkg.docs.get(n));
    for (const s of this.slides) { if (s.touched) over.set(s.part, s.doc); if (s.notesTouched) over.set(s.notesPart, s.notes); }
    const live = new Set(this.slides.map((s) => s.part));
    const gone = [...(await pkg.rels(this.main))].filter(([, r]) => r.type === 'slide' && !live.has(r.target));
    const pres = this.doc.cloneNode(true), root = pres.documentElement;
    const lst = kid(root, 'sldIdLst') || (() => { const l = pres.createElementNS(P, 'p:sldIdLst'); (kid(root, 'notesMasterIdLst') || kid(root, 'sldMasterIdLst')).after(l); return l; })();
    const olds = new Map(kids(lst).map((e) => [e.getAttribute('id'), e]));
    lst.replaceChildren(...this.slides.map((s) => { const o = olds.get(s.id); if (o) return o; const e = pres.createElementNS(P, 'p:sldId'); e.setAttribute('id', s.id); e.setAttributeNS(REL, 'r:id', s.rid); return e; }));
    const sections = deep(root, 'sectionLst')[0];
    if (sections) { // every slide has to be listed in exactly one section
      const secs = kids(sections, 'section'), of = new Map(); secs.forEach((x) => kids(kid(x, 'sldIdLst')).forEach((e) => of.set(e.getAttribute('id'), x)));
      secs.forEach((x) => kid(x, 'sldIdLst')?.replaceChildren());
      let cur = secs[0];
      for (const s of this.slides) { cur = of.get(s.id) || cur; const l = cur && kid(cur, 'sldIdLst'); if (l) { const e = pres.createElementNS(sections.namespaceURI, `${sections.prefix}:sldId`); e.setAttribute('id', s.id); l.append(e); } }
    }
    over.set(this.main, pres);
    if (gone.length) {
      const rn = Package.relsName(this.main), rd = (await pkg.xml(rn)).cloneNode(true), ct = (await pkg.xml('[Content_Types].xml')).cloneNode(true), ids = new Set(gone.map(([id]) => id));
      kids(rd.documentElement).forEach((r) => { if (ids.has(r.getAttribute('Id'))) r.remove(); });
      for (const [, r] of gone) for (const part of [r.target, ...[...(await pkg.rels(r.target)).values()].filter((x) => x.type === 'notesSlide').map((x) => x.target)]) { skip.add(part); skip.add(Package.relsName(part)); }
      kids(ct.documentElement, 'Override').forEach((o) => { if (skip.has(o.getAttribute('PartName').slice(1))) o.remove(); });
      over.set(rn, rd); over.set('[Content_Types].xml', ct);
    }
    const out = new JSZip();
    for (const f of Object.values(pkg.zip.files)) if (!f.dir && !skip.has(f.name)) out.file(f.name, over.has(f.name) ? serialize(over.get(f.name)) : await f.async('uint8array'));
    return out.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  }
}

/* ---------- text editing on the XML ---------- */
const mk = (ref, name) => ref.ownerDocument.createElementNS(A, `a:${name}`);
const inline = (p) => kids(p).filter((c) => /^(r|br|fld)$/.test(c.localName));
const len = (n) => (n.localName === 'r' ? kid(n, 't')?.textContent.length ?? 0 : 1);

/** Rebuilds the paragraphs of a txBody from the edited DOM. Returns true when anything changed. */
export function readBack(tx) {
  const { body } = tx, old = kids(body, 'p'), src = old.map(inline), out = [];
  const blocks = [...tx.childNodes].filter((n) => n.nodeType === 1 || n.data?.trim());
  for (const el of blocks) {
    const o = old[el.dataset?.p] || old[0], p = mk(body, 'p'), items = [];
    const walk = (n) => {
      if (n.nodeType === 3) { if (n.data) items.push({ text: n.data.replace(/[\u200b\n]/g, ''), of: n.parentElement.closest('[data-r]')?.dataset.r }); return; }
      if (n.dataset?.bu) return;
      if (n.localName === 'br') { items.push({ br: true }); return; }
      if (n.contentEditable === 'false' && n.dataset.r) { items.push({ fld: n.dataset.r }); return; }
      n.childNodes.forEach(walk);
    };
    walk(el);
    if (items.at(-1)?.br) items.pop();
    const pPr = kid(o, 'pPr'); if (pPr) p.append(pPr.cloneNode(true));
    const node = (k) => { const [a, b] = (k || '').split('.'); return src[a]?.[b]; };
    const asRpr = (e, name = 'rPr') => { if (!e) return null; const r = mk(body, name); for (const a of e.attributes) r.setAttribute(a.name, a.value); r.append(...[...e.childNodes].map((c) => c.cloneNode(true))); return r; };
    let last = null, prev = kid(o, 'endParaRPr') || kid(src[el.dataset?.p]?.[0], 'rPr');
    for (const it of items) {
      if (it.fld) { const f = node(it.fld); if (f) p.append(f.cloneNode(true)); last = null; continue; }
      if (it.br) { const b = mk(body, 'br'), r = asRpr(prev); if (r) b.append(r); p.append(b); last = null; continue; }
      if (!it.text) continue;
      const s = node(it.of); if (s) prev = kid(s, 'rPr');
      if (last && last.of === it.of) { last.t.textContent += it.text; continue; }
      const r = mk(body, 'r'), t = mk(body, 't'), pr = asRpr(prev); if (pr) r.append(pr);
      t.textContent = it.text; r.append(t); p.append(r); last = { of: it.of, t };
    }
    const end = kid(o, 'endParaRPr');
    if (end) p.append(end.cloneNode(true)); else if (!inline(p).length && prev) p.append(asRpr(prev, 'endParaRPr'));
    out.push(p);
  }
  if (!out.length) { const p = mk(body, 'p'), f = src[0]?.[0], pr = kid(old[0], 'pPr'); if (pr) p.append(pr.cloneNode(true)); const e = kid(old[0], 'endParaRPr') || kid(f, 'rPr'); if (e) { const r = mk(body, 'endParaRPr'); for (const a of e.attributes) r.setAttribute(a.name, a.value); r.append(...[...e.childNodes].map((c) => c.cloneNode(true))); p.append(r); } out.push(p); }
  const X = new XMLSerializer(), sig = (l) => l.map((p) => X.serializeToString(p)).join('');
  if (sig(old) === sig(out)) return false;
  const sig2 = (l) => l.map((p) => inline(p).map((n) => (n.localName === 'r' ? kid(n, 't')?.textContent : `<${n.localName}>`)).join('')).join('\n');
  // Splitting identical text into fewer runs is not an edit the user made.
  if (sig2(old) === sig2(out)) return false;
  old.forEach((p) => p.remove()); body.append(...out);
  return true;
}
export const wholeRange = (body) => ({ p0: 0, o0: 0, p1: kids(body, 'p').length - 1, o1: Infinity });
export function domRange(tx) {
  const s = getSelection(); if (!s.rangeCount || !tx.contains(s.anchorNode)) return null;
  const r = s.getRangeAt(0), ps = [...tx.children];
  const at = (node, off) => {
    if (node === tx) return off >= ps.length ? [ps.length - 1, Infinity] : [off, 0];
    const p = ps.findIndex((q) => q.contains(node)); let n = 0, done = false;
    const walk = (e) => {
      if (done || e.dataset?.bu) return;
      if (e === node && e.nodeType === 3) { n += off; done = true; return; }
      if (e.nodeType === 3) { n += e.data.length; return; }
      if (e.localName === 'br' || (e.contentEditable === 'false')) { n++; return; }
      [...e.childNodes].forEach((c, i) => { if (e === node && i === off) done = true; if (!done) walk(c); });
      if (e === node) done = true;
    };
    walk(ps[p]); return [p, n];
  };
  const [p0, o0] = at(r.startContainer, r.startOffset), [p1, o1] = at(r.endContainer, r.endOffset);
  return { p0, o0, p1, o1, collapsed: r.collapsed };
}
export function setDomRange(tx, { p0, o0, p1, o1 }) {
  const find = (pi, off) => {
    const p = tx.children[pi]; let n = off, res = null;
    const walk = (e) => { if (res || e.dataset?.bu) return; if (e.nodeType === 3) { if (n <= e.data.length) res = [e, n]; else n -= e.data.length; return; } if (e.localName === 'br' || e.contentEditable === 'false') { n--; return; } e.childNodes.forEach(walk); };
    walk(p); return res || [p, p.childNodes.length];
  };
  const r = document.createRange(); r.setStart(...find(p0, o0)); r.setEnd(...find(p1, o1));
  const s = getSelection(); s.removeAllRanges(); s.addRange(r);
}
export function formatRuns(body, rg, fn) {
  const ps = kids(body, 'p');
  for (let i = rg.p0; i <= rg.p1; i++) {
    const p = ps[i], a = i === rg.p0 ? rg.o0 : 0, b = i === rg.p1 ? rg.o1 : Infinity; let pos = 0, all = true;
    for (let n of inline(p)) {
      const L = len(n), s = Math.max(a, pos) - pos, e = Math.min(b, pos + L) - pos; pos += L;
      if (e <= s) { if (L) all = false; continue; }
      if (n.localName === 'r' && (s > 0 || e < L)) {
        all = false; const text = kid(n, 't').textContent;
        if (s > 0) { const c = n.cloneNode(true); kid(c, 't').textContent = text.slice(0, s); n.before(c); }
        if (e < L) { const c = n.cloneNode(true); kid(c, 't').textContent = text.slice(e); n.after(c); }
        kid(n, 't').textContent = text.slice(s, e);
      }
      let pr = kid(n, 'rPr'); if (!pr) { pr = mk(body, 'rPr'); n.prepend(pr); }
      fn(pr);
    }
    if (all) { let e = kid(p, 'endParaRPr'); if (!e) { e = mk(body, 'endParaRPr'); p.append(e); } fn(e); }
  }
}
export function formatParas(body, rg, fn) {
  kids(body, 'p').slice(rg.p0, rg.p1 + 1).forEach((p) => { let e = kid(p, 'pPr'); if (!e) { e = mk(body, 'pPr'); p.prepend(e); } fn(e); });
}
export function setFill(el, hex) {
  kids(el).filter((c) => /^(solidFill|gradFill|noFill|pattFill|blipFill|grpFill)$/.test(c.localName)).forEach((c) => c.remove());
  const f = mk(el, hex ? 'solidFill' : 'noFill');
  if (hex) { const c = mk(el, 'srgbClr'); c.setAttribute('val', hex.slice(1).toUpperCase()); f.append(c); }
  const after = kids(el).filter((c) => /^(xfrm|custGeom|prstGeom)$/.test(c.localName) || (c.localName === 'ln' && /rPr$|RPr$/i.test(el.localName))).at(-1);
  after ? after.after(f) : el.prepend(f);
}
export function setFont(pr, name) {
  kids(pr).filter((c) => /^(latin|ea)$/.test(c.localName)).forEach((c) => c.remove());
  const next = kids(pr).find((c) => /^(cs|sym|hlinkClick|hlinkMouseOver|rtl|extLst)$/.test(c.localName));
  for (const k of ['latin', 'ea']) { const e = mk(pr, k); e.setAttribute('typeface', name); next ? next.before(e) : pr.append(e); }
}
export function setBullet(pPr, kind) {
  kids(pPr).filter((c) => /^bu(None|Char|AutoNum|Font|Blip)$/.test(c.localName)).forEach((c) => c.remove());
  const next = kids(pPr).find((c) => /^(tabLst|defRPr|extLst)$/.test(c.localName)), put = (e) => (next ? next.before(e) : pPr.append(e));
  if (kind === 'none') { put(mk(pPr, 'buNone')); pPr.setAttribute('marL', '0'); pPr.setAttribute('indent', '0'); return; }
  const lvl = +pPr.getAttribute('lvl') || 0;
  pPr.setAttribute('marL', String(342900 + lvl * 457200)); pPr.setAttribute('indent', '-342900');
  if (kind === 'num') { const e = mk(pPr, 'buAutoNum'); e.setAttribute('type', 'arabicPeriod'); put(e); } else { const f = mk(pPr, 'buFont'); f.setAttribute('typeface', 'Arial'); put(f); const e = mk(pPr, 'buChar'); e.setAttribute('char', '•'); put(e); }
}
