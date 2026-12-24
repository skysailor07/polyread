import { kid, kids, path, deep, REL } from '../zip.js';
import { EMU, color, solid, fill, shapePath, customPath, OPEN_SHAPES, svg, drawChart } from '../drawing.js';
import { h } from '../ui.js';

const PT = 96 / 72;
const num = (e, k, d = 0) => { const v = e?.getAttribute(k); return v == null || v === '' ? d : +v; };
const WING = { l: '●', n: '■', 'Ø': '➢', 'ü': '✓', '§': '▪', q: '❑', v: '❖', o: '□', u: '◆', w: '⬥', 'à': '→', 'è': '➔', '\uf0d8': '➢', '\uf0fc': '✓', '\uf0a7': '▪', '\uf06c': '●', '\uf06e': '■', '\uf071': '❑', '\uf076': '❖' };
const CJK = /[\u2e80-\u9fff\uff00-\uffef\u3000-\u303f]/;

export const phOf = (sp) => deep(sp.children[0], 'ph')[0] || null;
export const spPrOf = (sp) => kid(sp, 'spPr') || kid(sp, 'grpSpPr');
export function xfrmOf(sp) { return sp.localName === 'graphicFrame' ? kid(sp, 'xfrm') : kid(spPrOf(sp), 'xfrm'); }
const KIND = { ctrTitle: 'title', subTitle: 'body', obj: 'body' };

/** Finds the placeholder a shape inherits from on the given sheet. */
function match(sheet, ph) {
  if (!sheet || !ph) return null;
  const type = ph.getAttribute('type') || 'obj', idx = ph.getAttribute('idx');
  const all = deep(sheet.doc, 'ph').map((p) => ({ p, sp: p.closest('sp') || p.parentNode.parentNode.parentNode }));
  return (idx != null && all.find((x) => x.p.getAttribute('idx') === idx && sheet.isLayout) || all.find((x) => (x.p.getAttribute('type') || 'obj') === type)
    || all.find((x) => (KIND[x.p.getAttribute('type') || 'obj'] || x.p.getAttribute('type')) === (KIND[type] || type)) || null)?.sp ?? null;
}
export function chain(slide, sp) {
  const ph = phOf(sp);
  if (!ph) return { ph: null, list: [sp] };
  const l = match(slide.layout, ph), m = match(slide.master, (l && phOf(l)) || ph);
  return { ph, list: [sp, l, m].filter(Boolean) };
}
export function boxOf(slide, sp) {
  for (const s of chain(slide, sp).list) {
    const x = xfrmOf(s), off = kid(x, 'off'), ext = kid(x, 'ext');
    if (off && ext) return { x: num(off, 'x') / EMU, y: num(off, 'y') / EMU, w: num(ext, 'cx') / EMU, h: num(ext, 'cy') / EMU, rot: num(x, 'rot') / 60000, fh: x.getAttribute('flipH') === '1', fv: x.getAttribute('flipV') === '1', x0: x };
  }
  return null;
}

/* ---------- text ---------- */
/** Level styles from weakest to strongest for a shape. */
function levelSources(slide, sp, ph, list) {
  const src = [], tx = kid(slide.master?.doc.documentElement, 'txStyles');
  const t = ph && (ph.getAttribute('type') || 'obj');
  src.push(slide.pres.defaults);
  if (tx) src.push(kid(tx, !ph ? 'otherStyle' : /title/i.test(t) && t !== 'subTitle' ? 'titleStyle' : /^(dt|ftr|sldNum)$/.test(t) ? 'otherStyle' : 'bodyStyle'));
  for (const s of list.slice().reverse()) src.push(path(s, 'txBody', 'lstStyle'));
  return src.filter(Boolean);
}
function paraStyle(srcs, p) {
  const pPr = kid(p, 'pPr'), lvl = num(pPr, 'lvl') + 1;
  const parts = [...srcs.map((s) => kid(s, `lvl${lvl}pPr`)), pPr].filter(Boolean);
  const attr = (k, d) => { for (let i = parts.length - 1; i >= 0; i--) if (parts[i].hasAttribute(k)) return parts[i].getAttribute(k); return d; };
  const child = (re) => { for (let i = parts.length - 1; i >= 0; i--) { const c = kids(parts[i]).find((x) => re.test(x.localName)); if (c) return c; } return null; };
  return { lvl, attr, child, runs: srcs.map((s) => path(s, `lvl${lvl}pPr`, 'defRPr')) };
}
export function runStyle(chainEls, env) {
  const attr = (k) => { for (let i = chainEls.length - 1; i >= 0; i--) if (chainEls[i]?.hasAttribute(k)) return chainEls[i].getAttribute(k); return null; };
  const child = (k) => { for (let i = chainEls.length - 1; i >= 0; i--) { const c = kid(chainEls[i], k); if (c) return c; } return null; };
  const face = (k) => { let f = child(k)?.getAttribute('typeface'); const m = /^\+(mj|mn)-(lt|ea|cs)$/.exec(f || ''); if (m) f = env.theme.fonts[m[1]]?.[m[2]]; return f || null; };
  let col = null; for (let i = chainEls.length - 1; i >= 0 && !col; i--) { const c = chainEls[i]; col = solid(c, env); if (!col && kid(c, 'gradFill')) col = color(deep(kid(c, 'gradFill'), 'gs')[0]?.children[0], env); }
  return { size: +(attr('sz') || 1800) / 100, bold: attr('b') === '1' || attr('b') === 'true', italic: attr('i') === '1' || attr('i') === 'true', underline: !!attr('u') && attr('u') !== 'none', strike: !!attr('strike') && attr('strike') !== 'noStrike', latin: face('latin'), ea: face('ea'), color: col?.css, base: +(attr('baseline') || 0), hl: child('highlight') && color(child('highlight').children[0], env)?.css, spc: +(attr('spc') || 0) / 100, link: child('hlinkClick') };
}
export function bodyProps(list) {
  const b = list.map((s) => path(s, 'txBody', 'bodyPr')).filter(Boolean);
  const at = (k, d) => { for (const x of b) if (x.hasAttribute(k)) return x.getAttribute(k); return d; };
  const fit = b.map((x) => kid(x, 'normAutofit') || kid(x, 'noAutofit') || kid(x, 'spAutoFit')).find(Boolean);
  return { l: +at('lIns', 91440) / EMU, r: +at('rIns', 91440) / EMU, t: +at('tIns', 45720) / EMU, b: +at('bIns', 45720) / EMU, anchor: at('anchor', 't'), wrap: at('wrap', 'square'), vert: at('vert', 'horz'), cols: +at('numCol', 1),
    scale: fit?.localName === 'normAutofit' ? num(fit, 'fontScale', 100000) / 100000 : 1, reduce: fit?.localName === 'normAutofit' ? num(fit, 'lnSpcReduction') / 100000 : 0, grow: fit?.localName === 'spAutoFit' };
}
const roman = (n) => { let s = ''; for (const [v, r] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]) while (n >= v) { s += r; n -= v; } return s; };
const zh = (n) => { const d = '零一二三四五六七八九'; return n < 10 ? d[n] : n < 20 ? `十${n % 10 ? d[n % 10] : ''}` : n < 100 ? `${d[Math.floor(n / 10)]}十${n % 10 ? d[n % 10] : ''}` : String(n); };
function autoNum(type, n) {
  const v = /^alphaLc/.test(type) ? String.fromCharCode(96 + ((n - 1) % 26) + 1) : /^alphaUc/.test(type) ? String.fromCharCode(64 + ((n - 1) % 26) + 1) : /^romanLc/.test(type) ? roman(n) : /^romanUc/.test(type) ? roman(n).toUpperCase() : /^ea1/.test(type) ? zh(n) : String(n);
  return /ParenBoth/.test(type) ? `(${v})` : /ParenR/.test(type) ? `${v})` : /^ea1ChtPeriod/.test(type) ? `${v}、` : /Plain/.test(type) ? v : `${v}.`;
}
const fam = (s) => [s.latin, s.ea].filter(Boolean).map((f) => `"${f.replace(/"/g, '')}"`).concat('"Microsoft JhengHei"', 'sans-serif').join(',');

/** Renders the paragraphs of a txBody. Paragraph and run elements carry indexes so edits can be mapped back. */
export function renderText(slide, sp, body, { srcs, weak = srcs.length, scale = 1, reduce = 0, base = [], env, editing = false }) {
  const counters = {};
  return kids(body, 'p').map((p, pi) => {
    const st = paraStyle(srcs, p), el = h('p', { dataset: { p: pi } });
    // Colours from the shape's style beat presentation-wide defaults but lose to the shape's own list styles.
    const runs = [...st.runs.slice(0, weak), ...base, ...st.runs.slice(weak)].filter(Boolean);
    const nodes = kids(p).filter((c) => /^(r|br|fld)$/.test(c.localName));
    let max = 0, cjk = false, first = null;
    nodes.forEach((r, ri) => {
      if (r.localName === 'br') { el.append(h('br')); return; }
      const s = runStyle([...runs, kid(r, 'rPr')], env), t = kid(r, 't')?.textContent ?? '';
      max = Math.max(max, s.size); first ??= s; cjk ||= CJK.test(t);
      const span = h('span', { dataset: { r: `${pi}.${ri}` } }, r.localName === 'fld' && r.getAttribute('type') === 'slidenum' ? String(slide.number ?? t) : t);
      if (r.localName === 'fld' && editing) span.contentEditable = 'false';
      Object.assign(span.style, { fontSize: `${s.size * scale * PT * (s.base ? 0.66 : 1)}px`, fontWeight: s.bold ? 700 : 400, fontStyle: s.italic ? 'italic' : '', fontFamily: fam(s), color: s.link ? hlink(env) : s.color || '', textDecoration: [s.underline || s.link ? 'underline' : '', s.strike ? 'line-through' : ''].join(' ').trim(), verticalAlign: s.base ? `${s.base / 1000 * 0.66}%` : '', background: s.hl || '', letterSpacing: s.spc ? `${s.spc * PT}px` : '' });
      el.append(span);
    });
    if (nodes.at(-1)?.localName === 'br') el.append(h('br'));
    const end = runStyle([...runs, kid(p, 'endParaRPr')], env);
    if (!nodes.length) { el.append(h('br')); max = end.size; first = end; Object.assign(el.style, { fontFamily: fam(end), color: end.color || '', fontWeight: end.bold ? 700 : 400 }); }
    el.style.fontSize = `${(max || end.size) * scale * PT}px`;
    const algn = st.attr('algn', 'l'); el.style.textAlign = { ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[algn] || 'left';
    const sp1 = (n) => { const e = kid(st.child(new RegExp(`^${n}$`)), 'spcPct'), q = kid(st.child(new RegExp(`^${n}$`)), 'spcPts'); return q ? { pts: num(q, 'val') / 100 } : e ? { pct: num(e, 'val') / 100000 } : null; };
    const ln = sp1('lnSpc'), unit = cjk ? 1.33 : 1.2;
    el.style.lineHeight = ln?.pts ? `${ln.pts * PT * scale}px` : String(unit * Math.max(0.5, (ln?.pct ?? 1) - reduce));
    const gap = (s) => (s?.pts ? s.pts * PT * scale : s?.pct ? s.pct * (max || end.size) * scale * PT * 1.2 : 0);
    el.style.marginTop = pi ? `${gap(sp1('spcBef'))}px` : 0; el.style.marginBottom = `${gap(sp1('spcAft'))}px`;
    const mar = +st.attr('marL', 0) / EMU, ind = +st.attr('indent', 0) / EMU;
    el.style.paddingLeft = `${Math.max(0, mar)}px`; el.style.textIndent = `${ind}px`;
    const bu = st.child(/^bu(None|Char|AutoNum|Blip)$/);
    if (bu?.localName === 'buAutoNum') { const k = st.lvl; counters[k] = (counters[k] ?? num(bu, 'startAt', 1) - 1) + 1; for (const q in counters) if (+q > k) delete counters[q]; } else if (nodes.length) for (const q in counters) if (+q >= st.lvl) delete counters[q];
    if (bu && bu.localName !== 'buNone' && (nodes.length || editing) && first) {
      const font = st.child(/^buFont$/)?.getAttribute('typeface') || '', ch = bu.getAttribute('char') || '•';
      const t = bu.localName === 'buAutoNum' ? autoNum(bu.getAttribute('type') || '', counters[st.lvl]) : bu.localName === 'buChar' ? (/wingdings/i.test(font) ? WING[ch] || '▪' : /symbol/i.test(font) ? '•' : ch) : '•';
      const pct = num(st.child(/^buSzPct$/), 'val', 100000) / 100000, bc = color(st.child(/^buClr$/)?.children[0], env)?.css || first.color;
      if (nodes.length) { // drawn as ::before so it can never be edited as text
        const b = h('span.bu', { contentEditable: 'false', dataset: { bu: 1 }, style: { fontSize: `${first.size * scale * PT * pct}px`, color: bc || '', minWidth: `${Math.max(0, -ind)}px`, textIndent: 0, userSelect: 'none', fontFamily: fam(first) } }, t);
        if (ind >= 0) b.style.marginRight = '6px';
        el.prepend(b);
      }
    }
    return el;
  });
}
const hlink = (env) => `#${env.theme.colors.hlink}`;

/* ---------- lines and fills ---------- */
let gid = 0;
function strokeOf(ln, ref, env) {
  const own = ln && fill(ln, env);
  if (own?.kind === 'none') return null;
  const idx = num(ref, 'idx'), refCol = idx ? color(ref.children[0], env) : null;
  const c = own?.kind === 'solid' ? own.css : own?.kind === 'grad' ? own.stops[0].css : refCol?.css;
  if (!c) return null;
  const w = (ln?.hasAttribute('w') ? num(ln, 'w') : idx ? env.theme.lines[idx - 1] ?? 9525 : 9525) / EMU;
  const d = kid(ln, 'prstDash')?.getAttribute('val'), u = Math.max(1, w);
  return { css: c, w, dash: { dash: [4, 3], sysDash: [3, 1], dot: [1, 3], sysDot: [1, 1], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3] }[d]?.map((v) => v * u).join(' '), head: kid(ln, 'headEnd')?.getAttribute('type'), tail: kid(ln, 'tailEnd')?.getAttribute('type') };
}
async function pictureStyle(slide, sheet, blipFill, el, stretchDefault = true) {
  const id = kid(blipFill, 'blip')?.getAttributeNS(REL, 'embed'), rel = sheet.rels.get(id);
  const url = rel && !rel.external && await slide.pres.pkg.imageUrl(rel.target);
  if (!url) { el.append(h('div', { style: { width: '100%', height: '100%', display: 'grid', placeItems: 'center', background: '#eceef1', color: '#666', fontSize: '13px' } }, '無法顯示的圖片格式')); return; }
  const src = kid(blipFill, 'srcRect'), [l, t, r, b] = ['l', 't', 'r', 'b'].map((k) => num(src, k) / 100000);
  const sw = 1 - l - r || 1, sh = 1 - t - b || 1, a = num(path(blipFill, 'blip', 'alphaModFix'), 'amt', 100000) / 100000;
  const box = h('div', { style: { position: 'absolute', inset: 0, overflow: 'hidden', opacity: a } }, h('img', { src: url, alt: '', draggable: false, style: { position: 'absolute', width: `${100 / sw}%`, height: `${100 / sh}%`, left: `${(-l / sw) * 100}%`, top: `${(-t / sh) * 100}%`, maxWidth: 'none' } }));
  el.append(box); return box;
}

/* ---------- shapes ---------- */
async function shape(ctx, sp, frame) {
  const { slide, sheet, env } = ctx, name = sp.localName;
  if (name === 'AlternateContent') { const c = kid(sp, 'Fallback') || kid(sp, 'Choice'); for (const s of kids(kid(sp, 'Choice')).concat(kids(c))) { const r = /^(sp|pic|grpSp|graphicFrame|cxnSp)$/.test(s.localName) && await shape(ctx, s, frame); if (r) return r; } return null; }
  if (!/^(sp|pic|grpSp|graphicFrame|cxnSp)$/.test(name) || kid(sp.children[0], 'cNvPr')?.getAttribute('hidden') === '1') return null;
  const ch = chain(slide, sp), box = boxOf(slide, sp);
  if (!box) return null;
  const { x, y, w, h: hh, rot, fh, fv } = { ...box, x: (box.x - frame.x) * frame.sx, y: (box.y - frame.y) * frame.sy, w: box.w * frame.sx, h: box.h * frame.sy };
  const el = h('div.sp', { style: { left: `${x}px`, top: `${y}px`, width: `${w}px`, height: `${hh}px`, transform: rot ? `rotate(${rot}deg)` : '' } });
  el.node = sp;
  if (name === 'grpSp') {
    const cx = xfrmOf(sp), co = kid(cx, 'chOff'), ce = kid(cx, 'chExt');
    const cw = num(ce, 'cx') / EMU || box.w, chh = num(ce, 'cy') / EMU || box.h;
    const f = { x: num(co, 'x') / EMU, y: num(co, 'y') / EMU, sx: w / cw || 1, sy: hh / chh || 1 };
    const g = fill(spPrOf(sp), env);
    for (const c of kids(sp)) { const e = await shape({ ...ctx, grp: g?.kind === 'grp' ? ctx.grp : g || ctx.grp }, c, f); if (e) el.append(e); }
    if (fh || fv) el.style.transform += ` scale(${fh ? -1 : 1},${fv ? -1 : 1})`;
    return el;
  }
  if (name === 'graphicFrame') {
    const data = path(sp, 'graphic', 'graphicData'), tbl = kid(data, 'tbl'), ce = kid(data, 'chart'), dgm = kid(data, 'relIds');
    if (tbl) el.append(table(ctx, tbl, w));
    else if (ce) {
      const part = sheet.rels.get(ce.getAttributeNS(REL, 'id'))?.target, d = part && await slide.pres.pkg.xml(part);
      el.append((d && drawChart(d, env, w, hh)) || note('圖表（這個類型無法預覽，存檔時會保留）'));
    } else if (dgm) {
      const alt = [...sheet.rels.values()].filter((r) => r.type === 'diagramDrawing');
      const all = deep(sheet.doc, 'relIds'), part = alt[all.indexOf(dgm)]?.target, d = part && await slide.pres.pkg.xml(part);
      if (d) { const sub = { ...ctx, sheet: { ...sheet, rels: await slide.pres.pkg.rels(part) }, dgm: true }; for (const s of kids(kid(d.documentElement, 'spTree'), 'sp')) { const e = await shape(sub, s, { x: 0, y: 0, sx: 1, sy: 1 }); if (e) el.append(e); } } else el.append(note('SmartArt（無法預覽，存檔時會保留）'));
    } else el.append(note('內嵌物件（無法預覽，存檔時會保留）'));
    return el;
  }
  // geometry
  const pr = ch.list.map(spPrOf).filter(Boolean), geoEl = pr.map((p) => kid(p, 'prstGeom') || kid(p, 'custGeom')).find(Boolean);
  const style = kid(sp, 'style'), env2 = env;
  const preset = geoEl?.localName === 'prstGeom' ? geoEl.getAttribute('prst') : geoEl ? 'custom' : 'rect';
  const adj = Object.fromEntries(kids(kid(geoEl, 'avLst'), 'gd').map((g) => [g.getAttribute('name'), +g.getAttribute('fmla').replace('val ', '')]));
  const d = preset === 'custom' ? customPath(geoEl, w, hh) : shapePath(preset, w, hh, adj);
  let fl = name === 'cxnSp' || OPEN_SHAPES.test(preset) ? { kind: 'none' } : pr.map((p) => fill(p, env2)).find(Boolean);
  if (fl?.kind === 'grp') fl = ctx.grp;
  if (!fl && num(kid(style, 'fillRef'), 'idx')) { const c = color(kid(style, 'fillRef').children[0], env); if (c) fl = { kind: 'solid', css: c.css }; }
  const st = strokeOf(pr.map((p) => kid(p, 'ln')).find(Boolean), kid(style, 'lnRef'), env);
  if (name === 'pic') {
    const b = await pictureStyle(slide, sheet, kid(sp, 'blipFill'), el);
    if (b && preset !== 'rect') b.style.clipPath = `path("${d}")`;
    if (b && (fh || fv)) b.style.transform = `scale(${fh ? -1 : 1},${fv ? -1 : 1})`;
  } else if (fl?.kind === 'img') { const b = await pictureStyle(slide, sheet, fl.el, el); if (b && preset !== 'rect') b.style.clipPath = `path("${d}")`; }
  if ((fl && /solid|grad/.test(fl.kind)) || st) {
    const s = svg('svg', { viewBox: `0 0 ${Math.max(w, 0.01)} ${Math.max(hh, 0.01)}`, preserveAspectRatio: 'none' });
    let paint = 'none';
    if (fl?.kind === 'solid') paint = fl.css;
    else if (fl?.kind === 'grad') {
      const id = `g${++gid}`, t = (fl.ang * Math.PI) / 180, dx = Math.cos(t) / 2, dy = Math.sin(t) / 2;
      s.append(svg(fl.radial ? 'radialGradient' : 'linearGradient', fl.radial ? { id } : { id, x1: 0.5 - dx, y1: 0.5 - dy, x2: 0.5 + dx, y2: 0.5 + dy }, ...fl.stops.map((q) => svg('stop', { offset: `${q.pos}%`, 'stop-color': q.css })))); paint = `url(#${id})`;
    }
    const p = svg('path', { d, fill: paint, 'fill-rule': 'evenodd', stroke: st?.css ?? 'none', 'stroke-width': st?.w, 'stroke-dasharray': st?.dash });
    if (st) for (const [k, t] of [['start', st.head], ['end', st.tail]]) if (t && t !== 'none') {
      const id = `m${++gid}`; s.append(svg('marker', { id, viewBox: '0 0 10 10', refX: t === 'oval' ? 5 : 8, refY: 5, markerWidth: 4, markerHeight: 4, orient: 'auto-start-reverse' }, svg('path', { d: t === 'oval' ? 'M1 5a4 4 0 1 1 8 0a4 4 0 1 1-8 0' : t === 'arrow' ? 'M1 1L9 5L1 9' : 'M0 0L10 5L0 10Z', fill: t === 'arrow' ? 'none' : st.css, stroke: t === 'arrow' ? st.css : 'none', 'stroke-width': 2 }))); p.setAttribute(`marker-${k}`, `url(#${id})`);
    }
    if (fh || fv) p.setAttribute('transform', `translate(${fh ? w : 0} ${fv ? hh : 0}) scale(${fh ? -1 : 1} ${fv ? -1 : 1})`);
    s.append(p); el.prepend(s);
    const sh = pr.map((q) => path(q, 'effectLst', 'outerShdw')).find(Boolean);
    if (sh) { const a = (num(sh, 'dir') / 60000) * Math.PI / 180, q = num(sh, 'dist') / EMU; s.style.filter = `drop-shadow(${q * Math.cos(a)}px ${q * Math.sin(a)}px ${num(sh, 'blurRad') / EMU / 2}px ${color(sh.children[0], env)?.css || '#0004'})`; }
  }
  // text
  const body = kid(sp, 'txBody');
  if (body) {
    const b = bodyProps(ch.list), fontRef = kid(style, 'fontRef'), base = [];
    if (fontRef?.children.length) { const f = sp.ownerDocument.createElementNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'a:defRPr'), s2 = sp.ownerDocument.createElementNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'a:solidFill'); s2.append(fontRef.children[0].cloneNode(true)); f.append(s2); base.push(f); }
    let tb = { l: 0, t: 0, r: 0, b: 0 };
    if (preset === 'ellipse') tb = { l: w * 0.146, r: w * 0.146, t: hh * 0.146, b: hh * 0.146 };
    else if (/^(diamond|flowChartDecision)$/.test(preset)) tb = { l: w / 4, r: w / 4, t: hh / 4, b: hh / 4 };
    else if (preset === 'triangle') tb = { l: w / 4, r: w / 4, t: hh / 2, b: 0 };
    const t = kid(sp, 'txXfrm') && ctx.dgm ? (() => { const q = kid(sp, 'txXfrm'), o = kid(q, 'off'), e = kid(q, 'ext'); return { l: num(o, 'x') / EMU - box.x, t: num(o, 'y') / EMU - box.y, r: box.x + box.w - (num(o, 'x') + num(e, 'cx')) / EMU, b: box.y + box.h - (num(o, 'y') + num(e, 'cy')) / EMU }; })() : tb;
    const srcs = levelSources(slide, sp, ch.ph, ch.list);
    const tx = h('div.txb', { style: { left: `${t.l}px`, right: `${t.r}px`, top: `${t.t}px`, bottom: `${t.b}px`, padding: `${b.t}px ${b.r}px ${b.b}px ${b.l}px`, justifyContent: { ctr: 'center', b: 'flex-end' }[b.anchor] || 'flex-start' } });
    if (b.wrap === 'none') { tx.style.whiteSpace = 'nowrap'; tx.classList.add('nowrap'); }
    if (/^(eaVert|vert|wordArtVert|mongolianVert)$/.test(b.vert)) tx.style.writingMode = 'vertical-rl';
    if (b.vert === 'vert270') Object.assign(tx.style, { writingMode: 'vertical-rl', transform: 'rotate(180deg)' });
    if (b.cols > 1) { tx.style.display = 'block'; tx.style.columnCount = b.cols; }
    if (fv) tx.style.transform = 'rotate(180deg)';
    const opts = { srcs, weak: Math.max(0, srcs.length - ch.list.filter((s) => path(s, 'txBody', 'lstStyle')).length), scale: b.scale, reduce: b.reduce, base, env: ctx.dgm ? { ...env, map: null } : env };
    tx.render = (editing) => tx.replaceChildren(...renderText(slide, sp, body, { ...opts, editing }));
    tx.body = body; tx.render(false);
    const empty = !deep(body, 't').some((q) => q.textContent);
    if (ch.ph && empty && ctx.edit) { tx.classList.add('placeholder-empty'); tx.dataset.ph = /title/i.test(ch.ph.getAttribute('type')) && ch.ph.getAttribute('type') !== 'subTitle' ? '按兩下以編輯標題' : ch.ph.getAttribute('type') === 'subTitle' ? '按兩下以編輯副標題' : '按兩下以編輯文字'; tx.style.fontSize = '20px'; tx.style.textAlign = tx.firstChild?.style.textAlign || ''; }
    el.append(tx);
  }
  return el;
}
const note = (t) => h('div', { style: { position: 'absolute', inset: 0, display: 'grid', placeItems: 'center', border: '1px dashed #999', color: '#666', background: '#f6f7f8', fontSize: '14px', textAlign: 'center', padding: '6px' } }, t);

function table(ctx, tbl, width) {
  const { env, slide } = ctx, pr = kid(tbl, 'tblPr'), on = (k) => pr?.getAttribute(k) === '1';
  const sid = kid(pr, 'tableStyleId')?.textContent, ts = slide.pres.tableStyles?.get(sid);
  const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((c) => num(c, 'w') / EMU), rows = kids(tbl, 'tr');
  const t = h('table', { style: { width: `${cols.reduce((a, b) => a + b, 0) || width}px` } }, h('colgroup', cols.map((c) => h('col', { style: { width: `${c}px` } }))));
  const acc = `#${env.theme.colors.accent1}`;
  rows.forEach((tr, ri) => {
    const row = h('tr', { style: { height: `${num(tr, 'h') / EMU}px` } });
    kids(tr, 'tc').forEach((tc, ci) => {
      if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') return;
      const p = kid(tc, 'tcPr'), head = on('firstRow') && ri === 0, band = on('bandRow') && (ri - (on('firstRow') ? 1 : 0)) % 2 === 0 && !head;
      const parts = [ts && kid(ts, 'wholeTbl'), ts && band && kid(ts, 'band1H'), ts && on('firstCol') && ci === 0 && kid(ts, 'firstCol'), ts && on('lastRow') && ri === rows.length - 1 && kid(ts, 'lastRow'), ts && head && kid(ts, 'firstRow')].filter(Boolean);
      let bg = fill(p, env); if (!bg) for (const q of parts) bg = fill(path(q, 'tcStyle', 'fill'), env) || bg;
      const base = []; let bold = false;
      for (const q of parts) { const x = kid(q, 'tcTxStyle'); if (x) { if (x.getAttribute('b') === 'on') bold = true; const c = kids(x).find((k) => /Clr$/.test(k.localName)); if (c) { const D = tbl.ownerDocument, A = 'http://schemas.openxmlformats.org/drawingml/2006/main', r = D.createElementNS(A, 'a:defRPr'), s = D.createElementNS(A, 'a:solidFill'); s.append(c.cloneNode(true)); r.append(s); base.push(r); } } }
      if (bold) { const r = tbl.ownerDocument.createElementNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'a:defRPr'); r.setAttribute('b', '1'); base.push(r); }
      const td = h('td', { colSpan: num(tc, 'gridSpan', 1), rowSpan: num(tc, 'rowSpan', 1), style: { position: 'relative', padding: `${num(p, 'marT', 45720) / EMU}px ${num(p, 'marR', 91440) / EMU}px ${num(p, 'marB', 45720) / EMU}px ${num(p, 'marL', 91440) / EMU}px`, verticalAlign: { ctr: 'middle', b: 'bottom' }[p?.getAttribute('anchor')] || 'top', background: bg?.css || (sid && !ts && head ? acc : ''), color: sid && !ts && head ? '#fff' : '' } });
      for (const [k, side, inner, outer] of [['lnL', 'Left', 'insideV', 'left'], ['lnR', 'Right', 'insideV', 'right'], ['lnT', 'Top', 'insideH', 'top'], ['lnB', 'Bottom', 'insideH', 'bottom']]) {
        const own = kid(p, k); let s = own ? strokeOf(own, null, env) : null;
        if (!own) { const edge = { Left: ci === 0, Right: ci + num(tc, 'gridSpan', 1) === cols.length, Top: ri === 0, Bottom: ri === rows.length - 1 }[side]; for (const q of parts) { const bd = path(q, 'tcStyle', 'tcBdr'), l = kid(kid(bd, edge ? outer : inner) || (q.localName !== 'wholeTbl' ? kid(bd, outer) : null), 'ln'); if (l) s = strokeOf(l, null, env); } if (!parts.length && sid) s = { w: 1, css: '#fff' }; }
        if (s) td.style[`border${side}`] = `${Math.max(1, s.w)}px solid ${s.css}`;
      }
      const body = kid(tc, 'txBody');
      if (body) {
        const srcs = [slide.pres.defaults, path(slide.master?.doc.documentElement, 'txStyles', 'otherStyle')].filter(Boolean);
        const tx = h('div.txb', { style: { position: 'relative' } }); tx.body = body;
        tx.render = (editing) => tx.replaceChildren(...renderText(slide, null, body, { srcs, base, env, editing })); tx.render(false); td.append(tx);
      }
      row.append(td);
    });
    t.append(row);
  });
  return t;
}

/* ---------- slide ---------- */
export async function renderSlide(slide, { edit = false } = {}) {
  const { pres } = slide, W = pres.width, H = pres.height;
  const map = slide.map, env = { theme: slide.theme, map };
  const root = h('div.slide', { style: { width: `${W}px`, height: `${H}px`, color: `#${env.theme.colors[map.tx1 || 'dk1']}` } });
  for (const s of [slide, slide.layout, slide.master]) {
    const bg = s && path(s.doc.documentElement, 'cSld', 'bg'); if (!bg) continue;
    const ref = kid(bg, 'bgRef'), f = ref ? (() => { const c = color(ref.children[0], env); return c && { kind: 'solid', css: c.css }; })() : fill(kid(bg, 'bgPr'), env);
    if (f?.kind === 'img') { const b = h('div', { style: { position: 'absolute', inset: 0 } }); await pictureStyle(slide, s, f.el, b); root.append(b); } else if (f?.css) root.style.background = f.css;
    break;
  }
  const show = (s) => s?.doc.documentElement.getAttribute('showMasterSp') !== '0';
  const sheets = [show(slide) && show(slide.layout) ? slide.master : null, show(slide) ? slide.layout : null, slide].filter(Boolean);
  for (const s of sheets) for (const sp of kids(path(s.doc.documentElement, 'cSld', 'spTree'))) {
    if (s !== slide && deep(sp.children[0], 'ph').length) continue;
    let e = null; try { e = await shape({ slide, sheet: s, env, edit: edit && s === slide }, sp, { x: 0, y: 0, sx: 1, sy: 1 }); } catch (err) { console.warn('shape skipped', err); }
    if (!e) continue;
    if (s === slide) e.dataset.top = '1'; else { e.classList.add('locked'); e.style.pointerEvents = 'none'; }
    root.append(e);
  }
  return root;
}
