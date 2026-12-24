import { Package, kid, kids, deep, path, parseXml, serialize, esc, REL, JSZip } from '../zip.js';
import { parseTheme, hexRgb, tintRgb, css } from '../drawing.js';
import SSF from 'ssf';
import { XlError, E, addr, colName, colIndex, parseRef, parse, evaluate, depsOf, translate, shiftRefs, shiftSpan, renameInFormula, quoteSheet, unquote, mapRefs, fromFile, toFile, tidy, Unsupported, parseDate, MAXR, MAXC } from './formula.js';

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const INDEXED = '000000,FFFFFF,FF0000,00FF00,0000FF,FFFF00,FF00FF,00FFFF,000000,FFFFFF,FF0000,00FF00,0000FF,FFFF00,FF00FF,00FFFF,800000,008000,000080,808000,800080,008080,C0C0C0,808080,9999FF,993366,FFFFCC,CCFFFF,660066,FF8080,0066CC,CCCCFF,000080,FF00FF,FFFF00,00FFFF,800080,800000,008080,0000FF,00CCFF,CCFFFF,CCFFCC,FFFF99,99CCFF,FF99CC,CC99FF,FFCC99,3366FF,33CCCC,99CC00,FFCC00,FF9900,FF6600,666699,969696,003366,339966,003300,333300,993300,993366,333399,333333'.split(',');
const ORDER = 'sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst'.split(' ');
const attrsOf = (e, skip = []) => Object.fromEntries([...e.attributes].filter((a) => !skip.includes(a.name)).map((a) => [a.name, a.value]));
const attrStr = (o) => Object.entries(o).map(([k, v]) => ` ${k}="${esc(v)}"`).join('');
const siText = (si) => { let s = ''; for (const c of si.children) if (c.localName === 't') s += c.textContent; else if (c.localName === 'r') s += kid(c, 't')?.textContent ?? ''; return s.replace(/_x([0-9A-F]{4})_/gi, (_, x) => String.fromCharCode(parseInt(x, 16))); };
const k = (r, c) => r * 16384 + c;

/* Every field of a sheet is replaced, never mutated in place, so undo can simply keep old references. */
const FIELDS = ['name', 'cells', 'rows', 'cols', 'merges', 'doc', 'drawing', 'touched'];

export class Book {
  static async open(bytes) {
    const b = new Book(), pkg = b.pkg = await Package.open(bytes);
    b.main = [...(await pkg.rels('')).values()].find((r) => r.type === 'officeDocument')?.target || 'xl/workbook.xml';
    b.doc = await pkg.xml(b.main); if (!b.doc) throw new Error('不是有效的 Excel 檔案');
    b.rels = await pkg.rels(b.main); const rel = (t) => [...b.rels.values()].find((r) => r.type === t)?.target, root = b.doc.documentElement;
    b.date1904 = /^(1|true)$/.test(kid(root, 'workbookPr')?.getAttribute('date1904'));
    b.theme = parseTheme(rel('theme') && await pkg.xml(rel('theme')));
    b.stylesPart = rel('styles'); b.styles = b.stylesPart ? await pkg.xml(b.stylesPart) : null;
    if (!b.styles) { b.stylesPart = 'xl/styles.xml'; b.styles = parseXml(`<styleSheet xmlns="${M}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`); pkg.setXml(b.stylesPart, b.styles); await pkg.addRel(b.main, 'styles', b.stylesPart); await pkg.contentType(b.stylesPart, 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'); b.rels = await pkg.rels(b.main); }
    b.loadStyles();
    const sst = rel('sharedStrings') && await pkg.xml(rel('sharedStrings')); b.sst = sst ? kids(sst.documentElement, 'si').map(siText) : [];
    b.names = kids(kid(root, 'definedNames')).map((n) => ({ name: n.getAttribute('name'), local: n.getAttribute('localSheetId'), attrs: attrsOf(n), f: n.textContent }));
    b.sheets = []; b.charts = new Map();
    for (const s of kids(kid(root, 'sheets'))) {
      const rid = s.getAttributeNS(REL, 'id'), r = b.rels.get(rid); if (!r) continue;
      const sh = { name: s.getAttribute('name'), sheetId: s.getAttribute('sheetId'), rid, part: r.target, state: s.getAttribute('state') || 'visible', touched: false, kind: r.type };
      if (r.type === 'worksheet') await b.loadSheet(sh); else Object.assign(sh, { state: 'hidden', cells: new Map(), rows: new Map(), cols: [], merges: [], doc: null, drawing: null, other: true });
      b.sheets.push(sh);
    }
    if (!b.sheets.some((s) => !s.other)) throw new Error('活頁簿裡沒有工作表');
    b.calcMissing();
    return b;
  }

  async loadSheet(sh) {
    const doc = await this.pkg.xml(sh.part), root = doc.documentElement; this.pkg.docs.delete(sh.part);
    sh.cells = new Map(); sh.rows = new Map(); const data = kid(root, 'sheetData'), shared = new Map(); let pr = -1;
    for (const row of kids(data)) {
      const r = row.hasAttribute('r') ? +row.getAttribute('r') - 1 : pr + 1; pr = r; const ra = attrsOf(row, ['r', 'spans']); if (Object.keys(ra).length) sh.rows.set(r, ra);
      const line = new Map(); let pc = -1;
      for (const c of row.children) {
        const a = c.getAttribute('r'), ci = a ? colIndex(a.replace(/\d+/, '')) : pc + 1; pc = ci; const t = c.getAttribute('t') || 'n', v = kid(c, 'v')?.textContent, cell = { s: +c.getAttribute('s') || 0, v: null };
        if (t === 's') { cell.v = this.sst[+v] ?? ''; cell.sst = +v; } else if (t === 'inlineStr') cell.v = siText(kid(c, 'is')); else if (t === 'str') cell.v = v ?? ''; else if (t === 'b') cell.v = v === '1'; else if (t === 'e') cell.v = E[v] || new XlError(v); else if (t === 'd') cell.v = v; else if (v != null && v !== '') cell.v = +v;
        const f = kid(c, 'f');
        if (f) {
          const ft = f.getAttribute('t');
          if (ft === 'shared') { const si = f.getAttribute('si'); if (f.textContent) { shared.set(si, { f: fromFile(f.textContent), r, c: ci }); cell.f = shared.get(si).f; } else { const m = shared.get(si); if (m) cell.f = translate(m.f, r - m.r, ci - m.c); } }
          else if (ft === 'array' || ft === 'dataTable') { cell.f = fromFile(f.textContent); cell.fixed = { attrs: attrsOf(f), raw: f.textContent }; } else cell.f = fromFile(f.textContent);
          if (cell.f === '' || cell.f == null) delete cell.f; else if (v == null) cell.fresh = true;
        }
        for (const x of ['cm', 'vm']) if (c.hasAttribute(x)) (cell.meta ??= {})[x] = c.getAttribute(x);
        line.set(ci, cell);
      }
      if (line.size) sh.cells.set(r, line);
    }
    data?.replaceChildren();
    sh.cols = kids(kid(root, 'cols')).map((c) => ({ ...attrsOf(c), min: +c.getAttribute('min') - 1, max: +c.getAttribute('max') - 1 }));
    sh.merges = kids(kid(root, 'mergeCells')).map((m) => { const p = parseRef(m.getAttribute('ref')); return { r0: p.r0, c0: p.c0, r1: p.r1, c1: p.c1 }; });
    sh.doc = doc; const fp = kid(root, 'sheetFormatPr'); sh.defH = +fp?.getAttribute('defaultRowHeight') || 15; sh.setW = fp?.hasAttribute('defaultColWidth'); sh.defW = +fp?.getAttribute('defaultColWidth') || +fp?.getAttribute('baseColWidth') || 8;
    const view = path(root, 'sheetViews', 'sheetView'), pane = kid(view, 'pane'); sh.grid = view?.getAttribute('showGridLines') !== '0';
    sh.frozen = pane && /frozen/.test(pane.getAttribute('state')) ? { r: +pane.getAttribute('ySplit') || 0, c: +pane.getAttribute('xSplit') || 0 } : { r: 0, c: 0 };
    sh.rels = await this.pkg.rels(sh.part); const d = [...sh.rels.values()].find((r) => r.type === 'drawing')?.target; sh.drawing = d ? { part: d, doc: await this.pkg.xml(d), rels: await this.pkg.rels(d) } : null;
    if (sh.drawing) for (const r of sh.drawing.rels.values()) if (r.type === 'chart') this.charts.set(r.target, await this.pkg.xml(r.target));
    sh.tables = []; for (const r of sh.rels.values()) if (r.type === 'table') { const t = parseRef((await this.pkg.xml(r.target)).documentElement.getAttribute('ref')); sh.tables.push(t); }
    sh.pinned = [...sh.rels.values()].some((r) => /^(comments|threadedComment|pivotTable)$/.test(r.type));
  }
  bounds(sh) { if (sh._b?.of === sh.cells) return sh._b; let r = -1, c = -1; for (const [ri, l] of sh.cells) { if (ri > r) r = ri; for (const ci of l.keys()) if (ci > c) c = ci; } return (sh._b = { of: sh.cells, r, c }); }
  cell(sh, r, c) { return sh.cells.get(r)?.get(c); }
  byName(n) { n = n.toLowerCase(); return this.sheets.find((s) => s.name.toLowerCase() === n); }

  /* ---------- styles ---------- */
  loadStyles() { const root = this.styles.documentElement; this.X = Object.fromEntries(['fonts', 'fills', 'borders', 'cellXfs'].map((n) => { let e = kid(root, n); return [n, e]; })); this.fmts = Object.fromEntries(kids(kid(root, 'numFmts')).map((n) => [n.getAttribute('numFmtId'), n.getAttribute('formatCode')])); this.styleCache = []; this.patchCache = new Map(); this.lists = Object.fromEntries(Object.entries(this.X).map(([n, e]) => [n, kids(e)])); }
  color(e) { if (!e || e.getAttribute('auto') === '1') return null; let rgb; if (e.hasAttribute('rgb')) rgb = hexRgb(e.getAttribute('rgb').slice(-6)); else if (e.hasAttribute('theme')) rgb = hexRgb(this.theme.colors[['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'][+e.getAttribute('theme')]] || '000000'); else if (e.hasAttribute('indexed')) { const i = +e.getAttribute('indexed'); if (i >= 64) return null; rgb = hexRgb(INDEXED[i]); } else return null; const t = +e.getAttribute('tint') || 0; return css(t ? tintRgb(rgb, t) : rgb); }
  style(i) {
    if (this.styleCache[i]) return this.styleCache[i];
    const xf = this.lists.cellXfs[i] || this.lists.cellXfs[0], f = this.lists.fonts[+xf?.getAttribute('fontId') || 0], fl = kid(this.lists.fills[+xf?.getAttribute('fillId') || 0], 'patternFill'), gr = kid(this.lists.fills[+xf?.getAttribute('fillId') || 0], 'gradientFill'), bd = this.lists.borders[+xf?.getAttribute('borderId') || 0], al = kid(xf, 'alignment'), on = (n) => { const e = kid(f, n); return !!e && !/^(0|false|none)$/.test(e.getAttribute('val')); };
    const pt = fl?.getAttribute('patternType'), id = xf?.getAttribute('numFmtId') || '0', o = { size: +kid(f, 'sz')?.getAttribute('val') || 11, font: kid(f, 'name')?.getAttribute('val') || 'Calibri', bold: on('b'), italic: on('i'), underline: on('u'), strike: on('strike'), color: this.color(kid(f, 'color')) || '#000000', fill: pt && pt !== 'none' ? this.color(kid(fl, 'fgColor')) || (pt === 'solid' ? '#000000' : this.color(kid(fl, 'bgColor')) || '#dddddd') : gr ? this.color(kid(kid(gr, 'stop'), 'color')) : null, h: al?.getAttribute('horizontal') || 'general', v: al?.getAttribute('vertical') || 'bottom', wrap: /^(1|true)$/.test(al?.getAttribute('wrapText')), indent: +al?.getAttribute('indent') || 0, fmtId: id, fmt: this.fmts[id] ?? (id === '14' ? 'yyyy/m/d' : id === '22' ? 'yyyy/m/d h:mm' : SSF.get_table()[id] ?? 'General'), border: {} };
    for (const s of ['left', 'right', 'top', 'bottom']) { const e = kid(bd, s), t = e?.getAttribute('style'); if (t && t !== 'none') o.border[s] = { w: /thick|double/.test(t) ? 3 : /medium/.test(t) ? 2 : 1, dash: /dash/i.test(t) ? [4, 2] : /dot|hair/.test(t) ? [1, 2] : [], color: this.color(kid(e, 'color')) || '#000000' }; }
    return (this.styleCache[i] = o);
  }
  add(list, el) { const x = new XMLSerializer().serializeToString(el), l = this.lists[list], at = l.findIndex((e) => (e._x ??= new XMLSerializer().serializeToString(e)) === x); if (at >= 0) return at; this.X[list].append(el); l.push(el); this.X[list].setAttribute('count', String(l.length)); this.pkg.touch(this.stylesPart); return l.length - 1; }
  /** Returns the index of style `i` with a patch such as {bold, fill:'#rrggbb', h:'center', fmt:'0%', border:'all'}. */
  patch(i, p) {
    const key = `${i}|${JSON.stringify(p)}`; if (this.patchCache.has(key)) return this.patchCache.get(key);
    const D = this.styles, mk = (n, a = {}) => { const e = D.createElementNS(M, n); for (const q in a) e.setAttribute(q, a[q]); return e; }, xf = (this.lists.cellXfs[i] || this.lists.cellXfs[0]).cloneNode(true), rgb = (c) => ({ rgb: `FF${c.slice(1).toUpperCase()}` });
    if (['bold', 'italic', 'underline', 'strike', 'size', 'font', 'color'].some((n) => n in p)) {
      const f = (this.lists.fonts[+xf.getAttribute('fontId') || 0] || mk('font')).cloneNode(true), OR = ['b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'], put = (n, a) => { kid(f, n)?.remove(); if (!a) return; const e = mk(n, a), nx = kids(f).find((q) => OR.indexOf(q.localName) > OR.indexOf(n)); nx ? nx.before(e) : f.append(e); };
      for (const [n, t] of [['bold', 'b'], ['italic', 'i'], ['underline', 'u'], ['strike', 'strike']]) if (n in p) put(t, p[n] ? {} : null); if (p.size) put('sz', { val: p.size }); if (p.font) { put('name', { val: p.font }); put('scheme', null); put('charset', null); } if (p.color) put('color', rgb(p.color)); xf.setAttribute('fontId', this.add('fonts', f)); xf.setAttribute('applyFont', '1');
    }
    if ('fill' in p) { const f = mk('fill'), q = mk('patternFill', { patternType: p.fill ? 'solid' : 'none' }); if (p.fill) q.append(mk('fgColor', rgb(p.fill)), mk('bgColor', { indexed: 64 })); f.append(q); xf.setAttribute('fillId', p.fill ? this.add('fills', f) : 0); xf.setAttribute('applyFill', '1'); }
    if ('border' in p) { const b = mk('border'); for (const s of ['left', 'right', 'top', 'bottom']) { const e = mk(s, p.border ? { style: 'thin' } : {}); if (p.border) e.append(mk('color', { indexed: 64 })); b.append(e); } b.append(mk('diagonal')); xf.setAttribute('borderId', this.add('borders', b)); xf.setAttribute('applyBorder', '1'); }
    if (['h', 'v', 'wrap'].some((n) => n in p)) { let a = kid(xf, 'alignment'); if (!a) { a = mk('alignment'); xf.prepend(a); } if (p.h) a.setAttribute('horizontal', p.h); if (p.v) a.setAttribute('vertical', p.v); if ('wrap' in p) a.setAttribute('wrapText', p.wrap ? '1' : '0'); xf.setAttribute('applyAlignment', '1'); }
    if ('fmt' in p) { const table = SSF.get_table(); let id = Object.keys(this.fmts).find((q) => this.fmts[q] === p.fmt) ?? (p.fmtId != null ? String(p.fmtId) : Object.keys(table).find((q) => table[q] === p.fmt && !(q in this.fmts))); if (id == null) { id = String(Math.max(163, ...Object.keys(this.fmts).map(Number)) + 1); let n = kid(D.documentElement, 'numFmts'); if (!n) { n = mk('numFmts'); D.documentElement.prepend(n); } n.append(mk('numFmt', { numFmtId: id, formatCode: p.fmt })); n.setAttribute('count', String(kids(n).length)); this.fmts[id] = p.fmt; } xf.setAttribute('numFmtId', id); xf.setAttribute('applyNumberFormat', '1'); }
    const n = this.add('cellXfs', xf); this.pkg.touch(this.stylesPart); this.patchCache.set(key, n); return n;
  }
  /** Text shown for a cell plus an optional colour coming from the number format. */
  text(cell) {
    const v = cell?.v; if (v == null) return { t: '' }; if (v instanceof XlError) return { t: v.error, align: 'center' }; if (typeof v === 'boolean') return { t: v ? 'TRUE' : 'FALSE', align: 'center' };
    const st = this.style(cell.s), f = st.fmt; if (typeof v === 'string') { if (f.includes('@') && f !== '@') { try { return { t: SSF.format(f, v) }; } catch { /* odd format */ } } return { t: v }; }
    let t; try { t = f === 'General' ? SSF.format('General', v) : SSF.format(f, v, { date1904: this.date1904 }); } catch { t = String(v); }
    const sec = f.split(';'), red = v < 0 && /\[red\]/i.test(sec.length > 1 ? sec[1] : ''); return { t, align: 'right', color: red ? '#ff0000' : null };
  }

  /* ---------- snapshots ---------- */
  snap() { return { sheets: this.sheets.slice(), names: this.names, charts: this.charts, st: this.sheets.map((s) => Object.fromEntries(FIELDS.map((f) => [f, s[f]]))) }; }
  restore(s) { this.sheets = s.sheets.slice(); this.names = s.names; this.charts = s.charts; s.sheets.forEach((sh, i) => { Object.assign(sh, s.st[i]); sh.touched = true; }); this.graph = null; }

  /* ---------- editing ---------- */
  /** list: [[r, c, cell|null], ...]. Copies only the rows it changes. */
  put(sh, list) {
    const cells = new Map(sh.cells), own = new Set();
    for (const [r, c, v] of list) { let l = cells.get(r); if (!own.has(r)) { l = new Map(l); cells.set(r, l); own.add(r); } if (v && (v.v != null || v.f != null || v.s)) l.set(c, v); else l.delete(c); }
    for (const r of own) if (!cells.get(r).size) cells.delete(r); sh.cells = cells; sh.touched = true;
  }
  /** Turns what somebody typed into a cell. Throws SyntaxErr on a malformed formula. */
  interpret(text, old) {
    const s = old?.s || 0, general = this.style(s).fmt === 'General'; if (text === '') return s ? { s, v: null } : null; if (text[0] === "'") return { s, v: text.slice(1) }; if (this.style(s).fmt === '@' && text[0] !== '=') return { s, v: text };
    if (text[0] === '=' && text.length > 1) { const f = tidy(text.slice(1)); try { parse(f); } catch (e) { if (!(e instanceof Unsupported)) throw e; } return { s, f, v: null }; }
    const x = text.trim(); if (/^true$/i.test(x)) return { s, v: true }; if (/^false$/i.test(x)) return { s, v: false };
    let m = /^([-+]?)(NT\$|\$)?\s*([-+]?(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d*)?(?:e[+-]?\d+)?)(%?)$/i.exec(x);
    if (m && /\d/.test(m[3])) { const n = +m[3].replace(/,/g, '') * (m[1] === '-' ? -1 : 1); if (Number.isFinite(n)) { const fmt = m[4] ? (/\./.test(m[3]) ? '0.00%' : '0%') : m[2] ? `"${m[2].toUpperCase()}"#,##0${/\./.test(m[3]) ? '.00' : ''}` : m[3].includes(',') ? (/\./.test(m[3]) ? '#,##0.00' : '#,##0') : null; return { s: fmt && general ? this.patch(s, { fmt }) : s, v: m[4] ? +(n / 100).toPrecision(15) : n }; } }
    const d = parseDate(x); if (d) return { s: general ? this.patch(s, { fmt: d.fmt === 14 ? 'yyyy/m/d' : SSF.get_table()[d.fmt], fmtId: d.fmt }) : s, v: d.v - (this.date1904 && d.v >= 1 ? 1462 : 0) }; return { s, v: text };
  }
  editText(cell) {
    if (!cell) return ''; if (cell.f != null) return `=${cell.f}`; const v = cell.v; if (v == null) return ''; if (v instanceof XlError) return v.error; if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'; if (typeof v === 'string') return this.looksTyped(v) ? `'${v}` : v;
    const f = this.style(cell.s).fmt; if (SSF.is_date(f)) { const t = v < 1 ? 'h:mm:ss' : v % 1 ? 'yyyy/m/d h:mm:ss' : 'yyyy/m/d'; return SSF.format(t, v, { date1904: this.date1904 }); } return f.includes('%') ? `${+(v * 100).toPrecision(15)}%` : String(v);
  }
  looksTyped(v) { return v !== '' && (/^[=']/.test(v) || /^(true|false)$/i.test(v) || /^[-+]?(\d[\d,]*\.?\d*|\.\d+)(e[+-]?\d+)?%?$/i.test(v) || !!parseDate(v)); }

  /* ---------- calculation ---------- */
  nameAst(n, sheet) { const own = this.sheets.findIndex((s) => s.name === sheet), l = this.names.filter((x) => x.name.toLowerCase() === n.toLowerCase()), d = l.find((x) => x.local != null && +x.local === own) || l.find((x) => x.local == null); if (!d) return null; try { return parse(fromFile(d.f)); } catch { throw new Unsupported(n); } }
  buildGraph() {
    const g = { one: new Map(), wide: [], loose: [] }; for (const sh of this.sheets) for (const [r, l] of sh.cells) for (const [c, cell] of l) if (cell.f != null && !cell.fixed) this.link(g, sh, r, c, cell.f); this.graph = g; return g;
  }
  link(g, sh, r, c, f) {
    const node = { sh, r, c }; let d; try { d = depsOf(parse(f), (n, s) => { try { return this.nameAst(n, s ?? sh.name); } catch { return null; } }); } catch { return; }
    if (d.loose) g.loose.push(node); for (const q of d.refs) { const t = q.sheet == null ? sh : this.byName(q.sheet); if (!t) continue; if ((q.r1 - q.r0 + 1) * (q.c1 - q.c0 + 1) <= 4) for (let a = q.r0; a <= q.r1; a++) for (let b = q.c0; b <= q.c1; b++) { const id = `${t.sheetId}:${k(a, b)}`; g.one.has(id) ? g.one.get(id).push(node) : g.one.set(id, [node]); } else g.wide.push({ t, q, node }); }
  }
  /** Recalculates everything depending on the given cells: [[sheet, r, c], ...] */
  recalc(changed) {
    const g = this.buildGraph(), dirty = new Map(), id = (n) => `${n.sh.sheetId}:${k(n.r, n.c)}`, queue = changed.map(([sh, r, c]) => ({ sh, r, c })), add = (n) => { const i = id(n); if (!dirty.has(i)) { dirty.set(i, n); queue.push(n); } };
    for (const n of queue.slice()) if (this.cell(n.sh, n.r, n.c)?.f != null) dirty.set(id(n), n); g.loose.forEach(add);
    for (let i = 0; i < queue.length; i++) { const n = queue[i]; g.one.get(id(n))?.forEach(add); for (const w of g.wide) if (w.t === n.sh && n.r >= w.q.r0 && n.r <= w.q.r1 && n.c >= w.q.c0 && n.c <= w.q.c1) add(w.node); }
    this.run(dirty);
  }
  calcMissing() { const d = new Map(); for (const sh of this.sheets) for (const [r, l] of sh.cells) for (const [c, cell] of l) if (cell.fresh && !cell.fixed) d.set(`${sh.sheetId}:${k(r, c)}`, { sh, r, c }); if (d.size) { const t = this.sheets.map((s) => s.touched); this.run(d); this.sheets.forEach((s, i) => { s.touched = t[i]; }); } }
  run(dirty) {
    const done = new Map(), busy = new Set(), out = new Map();
    const get = (sh, r, c) => { const i = `${sh.sheetId}:${k(r, c)}`; if (dirty.has(i)) return calc(i); return this.cell(sh, r, c)?.v ?? null; };
    const calc = (i) => {
      if (done.has(i)) return done.get(i); if (busy.has(i)) throw new Unsupported('circular'); const n = dirty.get(i), cell = this.cell(n.sh, n.r, n.c); if (!cell || cell.f == null || cell.fixed) return cell?.v ?? null; busy.add(i); let v;
      const find = (s) => { const t = this.byName(s); if (!t) throw new Unsupported('external'); return t; };
      const ctx = { r: n.r, c: n.c, sheet: n.sh.name, cell: (s, r, c) => get(find(s), r, c), range: (s, q) => { const t = find(s), b = this.bounds(t), o = [], r1 = q.r1 - q.r0 > 2000 ? Math.min(q.r1, Math.max(b.r, q.r0)) : q.r1, c1 = q.c1 - q.c0 > 200 ? Math.min(q.c1, Math.max(b.c, q.c0)) : q.c1; for (let r = q.r0; r <= r1; r++) { const l = new Array(c1 - q.c0 + 1); for (let c = q.c0; c <= c1; c++) l[c - q.c0] = get(t, r, c); o.push(l); } return o; }, name: (x, s) => this.nameAst(x, s ?? n.sh.name), special: (q) => { const t = find(q.sheet); for (let r = q.r0; r <= Math.min(q.r1, this.bounds(t).r); r++) { if (t.rows.get(r)?.hidden === '1') return true; for (let c = q.c0; c <= q.c1; c++) if (/SUBTOTAL/.test(this.cell(t, r, c)?.f)) return true; } return false; } };
      try { v = evaluate(parse(cell.f), ctx); } catch (e) { v = /circular/.test(e.message) ? 0 : cell.v ?? E['#NAME?']; if (!(e instanceof Unsupported)) console.warn('formula', cell.f, e.message); } // keep Excel's last result when we cannot compute it
      busy.delete(i); done.set(i, v); if (!out.has(n.sh)) out.set(n.sh, []); out.get(n.sh).push([n.r, n.c, { ...cell, v, fresh: undefined }]); return v;
    };
    for (const i of dirty.keys()) calc(i); for (const [sh, l] of out) this.put(sh, l);
  }

  /* ---------- structure ---------- */
  blocked(sh, axis, at) { if (sh.pinned) return '這個工作表含有註解或樞紐分析表，目前無法插入或刪除列與欄'; if (sh.tables.some((t) => at <= t[axis === 'r' ? 'r1' : 'c1'])) return '這個動作會影響到格式化表格，目前無法執行'; if ([...sh.cells.values()].some((l) => [...l.values()].some((c) => c.fixed))) return '這個工作表含有陣列公式，目前無法插入或刪除列與欄'; return null; }
  /** Inserts (n>0) or deletes (n<0) rows/columns and rewrites every reference in the workbook. */
  shift(sh, axis, at, n) {
    const mv = (i) => (n > 0 ? (i >= at ? i + n : i) : i >= at - n ? i + n : i >= at ? -1 : i), row = axis === 'r', cells = new Map();
    for (const [r, l] of sh.cells) { if (row) { const q = mv(r); if (q >= 0) cells.set(q, l); } else { const m = new Map(); for (const [c, v] of l) { const q = mv(c); if (q >= 0) m.set(q, v); } if (m.size) cells.set(r, m); } } sh.cells = cells;
    if (row) { const m = new Map(); for (const [r, a] of sh.rows) { const q = mv(r); if (q >= 0) m.set(q, a); } sh.rows = m; } else sh.cols = sh.cols.flatMap((c) => { const v = shiftSpan(c.min, c.max, at, n); return v ? [{ ...c, min: v[0], max: Math.min(v[1], MAXC - 1) }] : []; });
    const box = (b) => { const v = row ? shiftSpan(b.r0, b.r1, at, n) : shiftSpan(b.c0, b.c1, at, n); return v && (row ? { ...b, r0: v[0], r1: Math.min(v[1], MAXR - 1) } : { ...b, c0: v[0], c1: Math.min(v[1], MAXC - 1) }); };
    sh.merges = sh.merges.map(box).filter((b) => b && (b.r0 !== b.r1 || b.c0 !== b.c1));
    const doc = sh.doc.cloneNode(true), fixRef = (s) => s.split(/\s+/).map((x) => { const p = parseRef(x); if (!p) return x; const b = box({ r0: p.r0, c0: p.c0, r1: p.r1, c1: p.c1 }); return b ? addr(b.r0, b.c0) + (p.b ? `:${addr(b.r1, b.c1)}` : '') : null; }).filter(Boolean).join(' ');
    const walk = (e) => { for (const a of ['ref', 'sqref', 'activeCell', 'topLeftCell']) if (e.hasAttribute(a)) { const v = fixRef(e.getAttribute(a)); if (v) e.setAttribute(a, v); else if (/^(conditionalFormatting|dataValidation|hyperlink|autoFilter|protectedRange|ignoredError)$/.test(e.localName)) { e.remove(); return; } else e.removeAttribute(a); } if (/^(formula|formula1|formula2|f)$/.test(e.localName) && !e.children.length) e.textContent = shiftRefs(e.textContent, sh.name, sh.name, axis, at, n); else if (e.localName === 'sqref') e.textContent = fixRef(e.textContent) || 'A1'; [...e.children].forEach(walk); };
    walk(doc.documentElement); const dv = kid(doc.documentElement, 'dataValidations'); if (dv) { if (!dv.children.length) dv.remove(); else dv.setAttribute('count', dv.children.length); } const hl = kid(doc.documentElement, 'hyperlinks'); if (hl && !hl.children.length) hl.remove(); sh.doc = doc;
    if (sh.drawing) { const d = sh.drawing.doc.cloneNode(true), tag = row ? 'row' : 'col'; for (const a of kids(d.documentElement)) for (const p of [kid(a, 'from'), kid(a, 'to')]) { const e = p && kid(p, tag); if (e) { const i = +e.textContent, q = mv(i); e.textContent = String(q < 0 ? at : q); } } sh.drawing = { ...sh.drawing, doc: d, dirty: true }; }
    const fix = (f, own) => shiftRefs(f, own, sh.name, axis, at, n); this.rewrite(fix, sh); sh.touched = true;
  }
  rewrite(fix) {
    for (const s of this.sheets) { const l = []; for (const [r, m] of s.cells) for (const [c, v] of m) if (v.f != null) { const f = fix(v.f, s.name); if (f !== v.f) l.push([r, c, { ...v, f, ...(v.fixed ? { fixed: { ...v.fixed, raw: toFile(f) } } : {}) }]); } if (l.length) this.put(s, l); }
    this.names = this.names.map((d) => ({ ...d, f: fix(d.f, d.local != null ? this.sheets[+d.local]?.name ?? '' : '') }));
    this.charts = new Map([...this.charts].map(([p, d]) => { const c = d.cloneNode(true); let hit = false; for (const f of deep(c, 'f')) { const v = fix(f.textContent, ''); if (v !== f.textContent) { f.textContent = v; hit = true; } } return [p, hit ? Object.assign(c, { dirty: true }) : d]; }));
  }
  checkName(name, self) { name = name.trim(); if (!name) return '名稱不能空白'; if (name.length > 31) return '名稱最多 31 個字'; if (/[\\/?*[\]:]/.test(name) || /^'|'$/.test(name)) return '名稱不能包含 \\ / ? * [ ] : 或以單引號開頭、結尾'; if (this.sheets.some((s) => s !== self && s.name.toLowerCase() === name.toLowerCase())) return '已經有同名的工作表'; return null; }
  rename(sh, name) { const from = sh.name; for (const s of this.sheets) if (s.doc && deep(s.doc, 'formula').concat(deep(s.doc, 'formula1'), deep(s.doc, 'formula2'), deep(s.doc, 'f')).some((e) => renameInFormula(e.textContent, from, name) !== e.textContent)) { const d = s.doc.cloneNode(true); for (const t of ['formula', 'formula1', 'formula2', 'f']) for (const e of deep(d, t)) if (!e.children.length) e.textContent = renameInFormula(e.textContent, from, name); s.doc = d; s.touched = true; } sh.name = name; this.rewrite((f) => renameInFormula(f, from, name)); }
  async addSheet() {
    let n = this.sheets.length + 1; while (this.byName(`工作表${n}`)) n++; const part = this.pkg.freeName('xl/worksheets/sheet', 'xml'), doc = parseXml(`<worksheet xmlns="${M}" xmlns:r="${REL}"><sheetData/></worksheet>`); this.pkg.put(part, serialize(doc)); await this.pkg.contentType(part, 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');
    const rid = await this.pkg.addRel(this.main, 'worksheet', part); this.lastId = Math.max(this.lastId || 0, ...this.sheets.map((s) => +s.sheetId)) + 1;
    return { name: `工作表${n}`, sheetId: String(this.lastId), rid, part, state: 'visible', touched: true, cells: new Map(), rows: new Map(), cols: [], merges: [], doc, drawing: null, rels: new Map(), tables: [], defH: 15, setW: false, defW: 8, grid: true, frozen: { r: 0, c: 0 }, added: true };
  }

  /* ---------- saving ---------- */
  sheetXml(sh) {
    const doc = sh.doc.cloneNode(true), root = doc.documentElement, place = (name) => { let e = kid(root, name); if (e) return e; e = doc.createElementNS(M, name); const next = kids(root).find((x) => ORDER.indexOf(x.localName) > ORDER.indexOf(name)); next ? next.before(e) : root.append(e); return e; };
    if (sh.cols.length) place('cols').replaceChildren(...sh.cols.slice().sort((a, b) => a.min - b.min).map((c) => { const e = doc.createElementNS(M, 'col'); for (const [n, v] of Object.entries({ ...c, min: c.min + 1, max: c.max + 1 })) e.setAttribute(n, v); return e; })); else kid(root, 'cols')?.remove();
    if (sh.merges.length) { const m = place('mergeCells'); m.setAttribute('count', sh.merges.length); m.replaceChildren(...sh.merges.map((b) => { const e = doc.createElementNS(M, 'mergeCell'); e.setAttribute('ref', `${addr(b.r0, b.c0)}:${addr(b.r1, b.c1)}`); return e; })); } else kid(root, 'mergeCells')?.remove();
    const b = this.bounds(sh), dim = kid(root, 'dimension'); if (dim) dim.setAttribute('ref', b.r < 0 ? 'A1' : `A1:${addr(b.r, b.c)}`); const data = place('sheetData'); data.replaceChildren(doc.createTextNode('@@DATA@@'));
    const out = []; for (const r of [...new Set([...sh.cells.keys(), ...sh.rows.keys()])].sort((x, y) => x - y)) {
      out.push(`<row r="${r + 1}"${attrStr(sh.rows.get(r) || {})}>`); const l = sh.cells.get(r);
      if (l) for (const c of [...l.keys()].sort((x, y) => x - y)) {
        const q = l.get(c), at = `<c r="${addr(r, c)}"${q.s ? ` s="${q.s}"` : ''}${attrStr(q.meta || {})}`, f = q.fixed ? `<f${attrStr(q.fixed.attrs)}>${esc(q.fixed.raw)}</f>` : q.f != null ? `<f>${esc(toFile(q.f))}</f>` : '', v = q.v;
        if (v == null) out.push(f ? `${at}>${f}</c>` : `${at}/>`); else if (typeof v === 'number') out.push(`${at}>${f}<v>${v}</v></c>`); else if (typeof v === 'boolean') out.push(`${at} t="b">${f}<v>${+v}</v></c>`); else if (v instanceof XlError) out.push(`${at} t="e">${f}<v>${esc(v.error)}</v></c>`); else if (f) out.push(`${at} t="str">${f}<v>${esc(v)}</v></c>`); else if (q.sst != null) out.push(`${at} t="s"><v>${q.sst}</v></c>`); else out.push(`${at} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`);
      } out.push('</row>');
    }
    return serialize(doc).replace('@@DATA@@', () => out.join(''));
  }
  async save() {
    const { pkg } = this, over = new Map(); for (const n of pkg.dirty) over.set(n, serialize(pkg.docs.get(n))); const touched = this.sheets.filter((s) => s.touched && !s.other), skip = new Set();
    for (const s of touched) over.set(s.part, this.sheetXml(s)); for (const s of this.sheets) if (s.drawing?.dirty) over.set(s.drawing.part, serialize(s.drawing.doc)); for (const [p, d] of this.charts) if (d.dirty) over.set(p, serialize(d));
    if (touched.length) {
      const d = this.doc.cloneNode(true), root = d.documentElement, sl = kid(root, 'sheets'), olds = new Map(kids(sl).map((e) => [e.getAttribute('sheetId'), e])); const put = (e, n) => { const O = 'fileVersion fileSharing workbookPr workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches'.split(' '), nx = kids(root).find((x) => O.indexOf(x.localName) > O.indexOf(n) || x.localName === 'extLst'); nx ? nx.before(e) : root.append(e); };
      sl.replaceChildren(...this.sheets.map((s) => { const e = olds.get(s.sheetId) || d.createElementNS(M, 'sheet'); e.setAttribute('name', s.name); e.setAttribute('sheetId', s.sheetId); e.setAttributeNS(REL, e.getAttributeNodeNS(REL, 'id')?.name || 'r:id', s.rid); return e; }));
      kid(root, 'definedNames')?.remove(); if (this.names.length) { const n = d.createElementNS(M, 'definedNames'); for (const x of this.names) { const e = d.createElementNS(M, 'definedName'); for (const a in x.attrs) e.setAttribute(a, x.attrs[a]); e.textContent = x.f; n.append(e); } put(n, 'definedNames'); }
      let cp = kid(root, 'calcPr'); if (!cp) { cp = d.createElementNS(M, 'calcPr'); put(cp, 'calcPr'); } cp.setAttribute('fullCalcOnLoad', '1'); over.set(this.main, serialize(d));
      // The calculation chain lists formula cells and would be stale; Excel rebuilds it. Undone new sheets are dropped too.
      const live = new Set(this.sheets.map((s) => s.rid)), rn = Package.relsName(this.main), rd = (await pkg.xml(rn)).cloneNode(true), ct = (await pkg.xml('[Content_Types].xml')).cloneNode(true); for (const [id, r] of await pkg.rels(this.main)) if (r.type === 'calcChain' || (r.type === 'worksheet' && !live.has(id))) { skip.add(r.target); kids(rd.documentElement).find((x) => x.getAttribute('Id') === id)?.remove(); } kids(ct.documentElement, 'Override').forEach((o) => { if (skip.has(o.getAttribute('PartName').slice(1))) o.remove(); }); over.set(rn, serialize(rd)); over.set('[Content_Types].xml', serialize(ct));
    }
    const out = new JSZip(); for (const f of Object.values(pkg.zip.files)) if (!f.dir && !skip.has(f.name)) out.file(f.name, over.has(f.name) ? over.get(f.name) : await f.async('uint8array')); return out.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  }
  /** Chart XML with its cached numbers replaced by what the cells hold now. */
  liveChart(part) {
    const d = this.charts.get(part)?.cloneNode(true); if (!d) return null;
    for (const ref of deep(d, 'numRef').concat(deep(d, 'strRef'))) { const f = kid(ref, 'f')?.textContent, m = /^(.+)!([^!,]+)$/.exec(f || ''), sh = m && this.byName(unquote(m[1])), p = m && parseRef(m[2]), c = kid(ref, 'numCache') || kid(ref, 'strCache'); if (!sh || sh.other || !p || !c || p.r1 - p.r0 > 5000 || p.c1 - p.c0 > 500) continue; const ns = c.namespaceURI, vals = []; for (let r = p.r0; r <= p.r1; r++) for (let q = p.c0; q <= p.c1; q++) vals.push(this.cell(sh, r, q)); kids(c, 'pt').forEach((x) => x.remove()); let n = kid(c, 'ptCount'); if (!n) { n = d.createElementNS(ns, 'c:ptCount'); c.append(n); } n.setAttribute('val', vals.length); vals.forEach((v, i) => { if (v?.v == null) return; const e = d.createElementNS(ns, 'c:pt'), t = d.createElementNS(ns, 'c:v'); e.setAttribute('idx', i); t.textContent = ref.localName === 'numRef' && c.localName === 'numCache' && !ref.closest('cat') ? (typeof v.v === 'number' ? v.v : '') : this.text(v).t; if (t.textContent === '') return; e.append(t); c.append(e); }); }
    return d;
  }
}
export { XlError, addr, colName, parseRef, translate, MAXR, MAXC, mapRefs, quoteSheet };
