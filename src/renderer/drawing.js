import { kid, kids, path, deep } from './zip.js';

export const EMU = 9525; // per CSS pixel
const NAMED = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', orange: 'FFA500' };

export function parseTheme(doc) {
  const t = { colors: { dk1: '000000', lt1: 'FFFFFF', dk2: '1F3044', lt2: 'E9ECEF', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' }, fonts: { mj: {}, mn: {} }, lines: [6350, 12700, 19050] };
  if (!doc) return t;
  for (const c of kids(deep(doc, 'clrScheme')[0])) { const v = c.children[0]; if (v) t.colors[c.localName] = v.getAttribute('lastClr') || v.getAttribute('val'); }
  for (const [k, n] of [['mj', 'majorFont'], ['mn', 'minorFont']]) {
    const f = deep(doc, n)[0];
    const hant = kids(f, 'font').find((x) => x.getAttribute('script') === 'Hant')?.getAttribute('typeface');
    t.fonts[k] = { lt: kid(f, 'latin')?.getAttribute('typeface'), ea: kid(f, 'ea')?.getAttribute('typeface') || hant, cs: kid(f, 'cs')?.getAttribute('typeface') };
  }
  const ln = kids(deep(doc, 'lnStyleLst')[0]).map((l) => +l.getAttribute('w') || 9525); if (ln.length) t.lines = ln;
  return t;
}

export const hexRgb = (x) => [0, 2, 4].map((i) => parseInt(x.slice(i, i + 2), 16) || 0);
function toHsl([r, g, b]) {
  r /= 255; g /= 255; b /= 255;
  const M = Math.max(r, g, b), m = Math.min(r, g, b), l = (M + m) / 2, d = M - m;
  if (!d) return [0, 0, l];
  const s = l > 0.5 ? d / (2 - M - m) : d / (M + m);
  const hh = M === r ? (g - b) / d + (g < b ? 6 : 0) : M === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [hh / 6, s, l];
}
function fromHsl([hh, s, l]) {
  const f = (n) => { const k = (n + hh * 12) % 12; return l - s * Math.min(l, 1 - l) * Math.max(-1, Math.min(k - 3, 9 - k, 1)); };
  return [f(0), f(8), f(4)].map((v) => Math.round(v * 255));
}
export function tintRgb(rgb, tint) { // spreadsheet-style tint
  const c = toHsl(rgb); c[2] = tint < 0 ? c[2] * (1 + tint) : c[2] * (1 - tint) + tint; return fromHsl(c);
}
// Office applies tint and shade to linear light, not to the stored sRGB values.
const lin = (c) => ((c /= 255) <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4), gam = (v) => Math.round(255 * (v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055));
export const css = (rgb, a = 1) => (a >= 1 ? `#${rgb.map((v) => v.toString(16).padStart(2, '0')).join('')}` : `rgba(${rgb.join(',')},${a})`);

/** env: {theme, map (clrMap), ph (placeholder colour element for style refs)} */
export function color(el, env) {
  if (!el) return null;
  const n = el.localName, v = el.getAttribute('val');
  let rgb, a = 1;
  if (n === 'srgbClr') rgb = hexRgb(v);
  else if (n === 'sysClr') rgb = hexRgb(el.getAttribute('lastClr') || (v === 'window' ? 'FFFFFF' : '000000'));
  else if (n === 'prstClr') rgb = hexRgb(NAMED[v] || '000000');
  else if (n === 'scrgbClr') rgb = ['r', 'g', 'b'].map((k) => Math.round(255 * Math.pow((+el.getAttribute(k) || 0) / 100000, 1 / 2.2)));
  else if (n === 'schemeClr') {
    if (v === 'phClr') { const c = color(env.ph, { ...env, ph: null }); if (!c) return null; rgb = c.rgb; a = c.a; }
    else rgb = hexRgb(env.theme.colors[env.map?.[v] || { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }[v] || v] || '000000');
  } else return null;
  for (const m of el.children) {
    const k = (+m.getAttribute('val') || 0) / 100000;
    if (m.localName === 'alpha') a = k;
    else if (m.localName === 'tint') rgb = rgb.map((c) => gam(lin(c) * k + 1 - k));
    else if (m.localName === 'shade') rgb = rgb.map((c) => gam(lin(c) * k));
    else if (/^(lum|sat)(Mod|Off)$/.test(m.localName)) {
      const c = toHsl(rgb), i = m.localName.startsWith('lum') ? 2 : 1;
      c[i] = Math.min(1, Math.max(0, m.localName.endsWith('Mod') ? c[i] * k : c[i] + k)); rgb = fromHsl(c);
    }
  }
  return { rgb, a, css: css(rgb, a) };
}
export const solid = (el, env) => { const f = el && (el.localName === 'solidFill' ? el : kid(el, 'solidFill')); return f ? color(f.children[0], env) : null; };

/** Returns {kind:'none'|'solid'|'grad'|'img', css, ...} or null when nothing is specified. */
export function fill(el, env) {
  for (const f of kids(el)) {
    if (f.localName === 'noFill') return { kind: 'none' };
    if (f.localName === 'solidFill') { const c = color(f.children[0], env); return c && { kind: 'solid', css: c.css }; }
    if (f.localName === 'gradFill') {
      const stops = kids(kid(f, 'gsLst')).map((g) => ({ pos: +g.getAttribute('pos') / 1000, css: color(g.children[0], env)?.css || '#000' })).sort((a, b) => a.pos - b.pos);
      if (!stops.length) continue;
      const lin = kid(f, 'lin'), ang = (+lin?.getAttribute('ang') || 0) / 60000;
      return { kind: 'grad', stops, ang, radial: !!kid(f, 'path'), css: kid(f, 'path') ? `radial-gradient(circle, ${stops.map((s) => `${s.css} ${s.pos}%`).join(',')})` : `linear-gradient(${ang + 90}deg, ${stops.map((s) => `${s.css} ${s.pos}%`).join(',')})` };
    }
    if (f.localName === 'pattFill') { const c = color(kid(f, 'bgClr')?.children[0], env) || color(kid(f, 'fgClr')?.children[0], env); return c && { kind: 'solid', css: c.css }; }
    if (f.localName === 'blipFill') return { kind: 'img', el: f };
    if (f.localName === 'grpFill') return { kind: 'grp' };
  }
  return null;
}

/* ---------- preset shapes ---------- */
const poly = (...p) => `M${p.map((q) => q.map((v) => +v.toFixed(2)).join(' ')).join('L')}Z`;
const rr = (w, h, a, b = a, c = a, d = a) => `M${a} 0H${w - b}${b ? `A${b} ${b} 0 0 1 ${w} ${b}` : ''}V${h - c}${c ? `A${c} ${c} 0 0 1 ${w - c} ${h}` : ''}H${d}${d ? `A${d} ${d} 0 0 1 0 ${h - d}` : ''}V${a}${a ? `A${a} ${a} 0 0 1 ${a} 0` : ''}Z`;
const el = (cx, cy, rx, ry) => `M${cx - rx} ${cy}A${rx} ${ry} 0 1 1 ${cx + rx} ${cy}A${rx} ${ry} 0 1 1 ${cx - rx} ${cy}Z`;
const ngon = (n, w, h, rot = -90, inner = 0) => {
  const pts = [], N = inner ? n * 2 : n;
  for (let i = 0; i < N; i++) { const r = inner && i % 2 ? inner : 1, t = ((rot + (i * 360) / N) * Math.PI) / 180; pts.push([w / 2 + (w / 2) * r * Math.cos(t), h / 2 + (h / 2) * r * Math.sin(t)]); }
  return poly(...pts);
};
const arcPt = (w, h, a) => { const t = (a / 60000 * Math.PI) / 180; return [w / 2 + (w / 2) * Math.cos(t), h / 2 + (h / 2) * Math.sin(t)]; };

export function shapePath(name, w, h, adj = {}) {
  const s = Math.min(w, h), A = (k, d) => (adj[k] ?? adj.adj ?? d) / 100000, B = (k, d) => (adj[k] ?? d) / 100000;
  const arrow = (W, H) => { const t = B('adj1', 50000), l = Math.min(W, Math.min(W, H) * B('adj2', 50000)), a = (H * (1 - t)) / 2; return [[0, a], [W - l, a], [W - l, 0], [W, H / 2], [W - l, H], [W - l, H - a], [0, H - a]]; };
  switch (name) {
    case 'roundRect': case 'flowChartAlternateProcess': return rr(w, h, s * Math.min(0.5, A('adj', 16667)));
    case 'flowChartTerminator': return rr(w, h, s / 2);
    case 'round1Rect': return rr(w, h, 0, s * A('adj', 16667), 0, 0);
    case 'round2SameRect': { const a = s * B('adj1', 16667), b = s * B('adj2', 0); return rr(w, h, a, a, b, b); }
    case 'round2DiagRect': { const a = s * B('adj1', 16667), b = s * B('adj2', 0); return rr(w, h, a, b, a, b); }
    case 'snip1Rect': { const a = s * A('adj', 16667); return poly([0, 0], [w - a, 0], [w, a], [w, h], [0, h]); }
    case 'snip2SameRect': { const a = s * B('adj1', 16667); return poly([a, 0], [w - a, 0], [w, a], [w, h], [0, h], [0, a]); }
    case 'ellipse': case 'flowChartConnector': case 'cloud': return el(w / 2, h / 2, w / 2, h / 2);
    case 'triangle': case 'flowChartExtract': return poly([w * A('adj', 50000), 0], [w, h], [0, h]);
    case 'flowChartMerge': return poly([0, 0], [w, 0], [w / 2, h]);
    case 'rtTriangle': return poly([0, 0], [w, h], [0, h]);
    case 'diamond': case 'flowChartDecision': return poly([w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]);
    case 'parallelogram': case 'flowChartInputOutput': { const a = s * A('adj', 25000); return poly([a, 0], [w, 0], [w - a, h], [0, h]); }
    case 'trapezoid': { const a = s * A('adj', 25000); return poly([a, 0], [w - a, 0], [w, h], [0, h]); }
    case 'hexagon': case 'flowChartPreparation': { const a = s * A('adj', 25000); return poly([a, 0], [w - a, 0], [w, h / 2], [w - a, h], [a, h], [0, h / 2]); }
    case 'octagon': { const a = s * A('adj', 29289); return poly([a, 0], [w - a, 0], [w, a], [w, h - a], [w - a, h], [a, h], [0, h - a], [0, a]); }
    case 'pentagon': return ngon(5, w, h);
    case 'homePlate': { const a = s * A('adj', 50000); return poly([0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h]); }
    case 'chevron': { const a = s * A('adj', 50000); return poly([0, 0], [w - a, 0], [w, h / 2], [w - a, h], [0, h], [a, h / 2]); }
    case 'rightArrow': return poly(...arrow(w, h));
    case 'leftArrow': return poly(...arrow(w, h).map(([x, y]) => [w - x, y]));
    case 'downArrow': return poly(...arrow(h, w).map(([x, y]) => [y, x]));
    case 'upArrow': return poly(...arrow(h, w).map(([x, y]) => [y, h - x]));
    case 'leftRightArrow': { const l = Math.min(w / 2, s * B('adj2', 50000)), a = (h * (1 - B('adj1', 50000))) / 2; return poly([0, h / 2], [l, 0], [l, a], [w - l, a], [w - l, 0], [w, h / 2], [w - l, h], [w - l, h - a], [l, h - a], [l, h]); }
    case 'star4': return ngon(4, w, h, -90, 0.38); case 'star5': return ngon(5, w, h, -90, 0.382); case 'star6': return ngon(6, w, h, -90, 0.577); case 'star8': return ngon(8, w, h, -90, 0.75);
    case 'plus': case 'mathPlus': { const a = s * A('adj', 25000); return poly([a, 0], [w - a, 0], [w - a, a], [w, a], [w, h - a], [w - a, h - a], [w - a, h], [a, h], [a, h - a], [0, h - a], [0, a], [a, a]); }
    case 'donut': { const a = s * A('adj', 25000); return el(w / 2, h / 2, w / 2, h / 2) + el(w / 2, h / 2, w / 2 - a, h / 2 - a); }
    case 'can': case 'flowChartMagneticDisk': { const a = s * A('adj', 25000) / 2; return `M0 ${a}A${w / 2} ${a} 0 0 1 ${w} ${a}V${h - a}A${w / 2} ${a} 0 0 1 0 ${h - a}ZM0 ${a}A${w / 2} ${a} 0 0 0 ${w} ${a}`; }
    case 'arc': case 'pie': case 'chord': {
      const a1 = adj.adj1 ?? (name === 'arc' ? 16200000 : 0), a2 = adj.adj2 ?? (name === 'arc' ? 0 : 16200000), p = arcPt(w, h, a1), q = arcPt(w, h, a2), big = ((a2 - a1 + 21600000) % 21600000) > 10800000 ? 1 : 0;
      return `M${p}A${w / 2} ${h / 2} 0 ${big} 1 ${q}${name === 'pie' ? `L${w / 2} ${h / 2}Z` : name === 'chord' ? 'Z' : ''}`;
    }
    case 'line': case 'straightConnector1': return `M0 0L${w} ${h}`;
    case 'bentConnector3': { const x = w * B('adj1', 50000); return `M0 0H${x}V${h}H${w}`; }
    case 'bentConnector2': return `M0 0H${w}V${h}`;
    case 'curvedConnector3': { const x = w * B('adj1', 50000); return `M0 0C${x} 0 ${x} ${h} ${w} ${h}`; }
    case 'leftBracket': { const a = Math.min(h / 2, s * A('adj', 8333)); return `M${w} 0A${w} ${a} 0 0 0 0 ${a}V${h - a}A${w} ${a} 0 0 0 ${w} ${h}`; }
    case 'rightBracket': { const a = Math.min(h / 2, s * A('adj', 8333)); return `M0 0A${w} ${a} 0 0 1 ${w} ${a}V${h - a}A${w} ${a} 0 0 1 0 ${h}`; }
    case 'leftBrace': { const a = Math.min(h / 4, s * B('adj1', 8333)), x = w / 2; return `M${w} 0A${x} ${a} 0 0 0 ${x} ${a}V${h / 2 - a}A${x} ${a} 0 0 1 0 ${h / 2}A${x} ${a} 0 0 1 ${x} ${h / 2 + a}V${h - a}A${x} ${a} 0 0 0 ${w} ${h}`; }
    case 'rightBrace': { const a = Math.min(h / 4, s * B('adj1', 8333)), x = w / 2; return `M0 0A${x} ${a} 0 0 1 ${x} ${a}V${h / 2 - a}A${x} ${a} 0 0 0 ${w} ${h / 2}A${x} ${a} 0 0 0 ${x} ${h / 2 + a}V${h - a}A${x} ${a} 0 0 1 0 ${h}`; }
    case 'wedgeRectCallout': case 'wedgeRoundRectCallout': case 'wedgeEllipseCallout': {
      const x = w / 2 + w * B('adj1', -20833), y = h / 2 + h * B('adj2', 62500);
      const body = name === 'wedgeRectCallout' ? rr(w, h, 0) : name === 'wedgeEllipseCallout' ? el(w / 2, h / 2, w / 2, h / 2) : rr(w, h, s * B('adj3', 16667));
      const vert = Math.abs(y - h / 2) / h > Math.abs(x - w / 2) / w, k = name === 'wedgeEllipseCallout' ? 0.12 : 0;
      const tail = vert ? [[w * (x < w / 2 ? 0.2 : 0.6), y < 0 ? h * k : h * (1 - k)], [x, y], [w * (x < w / 2 ? 0.4 : 0.8), y < 0 ? h * k : h * (1 - k)]] : [[x < 0 ? w * k : w * (1 - k), h * 0.3], [x, y], [x < 0 ? w * k : w * (1 - k), h * 0.6]];
      return body + poly(...tail);
    }
    case 'flowChartDocument': return `M0 0H${w}V${h * 0.85}C${w * 0.6} ${h * 0.7} ${w * 0.4} ${h * 1.1} 0 ${h * 0.93}Z`;
    default: return rr(w, h, 0);
  }
}
export const OPEN_SHAPES = /^(line|straightConnector1|(bent|curved)Connector\d|arc|left(Bracket|Brace)|right(Bracket|Brace))$/;

export function customPath(geom, w, h) {
  let d = '';
  for (const p of kids(kid(geom, 'pathLst'), 'path')) {
    const pw = +p.getAttribute('w') || w * EMU, ph = +p.getAttribute('h') || h * EMU, sx = w / pw, sy = h / ph;
    const names = { l: 0, t: 0, r: pw, b: ph, w: pw, h: ph, hc: pw / 2, vc: ph / 2 };
    const num = (v) => (v in names ? names[v] : +v || 0);
    const pt = (e) => [num(e.getAttribute('x')) * sx, num(e.getAttribute('y')) * sy];
    let cur = [0, 0];
    for (const c of p.children) {
      const pts = kids(c, 'pt').map(pt);
      if (c.localName === 'moveTo') d += `M${pts[0]}`;
      else if (c.localName === 'lnTo') d += `L${pts[0]}`;
      else if (c.localName === 'cubicBezTo') d += `C${pts.join(' ')}`;
      else if (c.localName === 'quadBezTo') d += `Q${pts.join(' ')}`;
      else if (c.localName === 'close') d += 'Z';
      else if (c.localName === 'arcTo') {
        const rx = num(c.getAttribute('wR')) * sx, ry = num(c.getAttribute('hR')) * sy, st = (num(c.getAttribute('stAng')) / 60000) * Math.PI / 180, sw = (num(c.getAttribute('swAng')) / 60000) * Math.PI / 180;
        const end = [cur[0] - rx * Math.cos(st) + rx * Math.cos(st + sw), cur[1] - ry * Math.sin(st) + ry * Math.sin(st + sw)];
        d += `A${rx} ${ry} 0 ${Math.abs(sw) > Math.PI ? 1 : 0} ${sw > 0 ? 1 : 0} ${end}`; cur = end; continue;
      }
      if (pts.length) cur = pts.at(-1);
    }
  }
  return d;
}

/* ---------- charts ---------- */
const NS = 'http://www.w3.org/2000/svg';
export function svg(tag, attrs = {}, ...ch) { const e = document.createElementNS(NS, tag); for (const [k, v] of Object.entries(attrs)) if (v != null) e.setAttribute(k, v); e.append(...ch); return e; }

function cache(el, num) {
  const c = el && (deep(el, num ? 'numCache' : 'strCache')[0] || deep(el, 'numCache')[0] || deep(el, 'strLit')[0] || deep(el, 'numLit')[0]);
  if (!c) return [];
  const out = new Array(+kid(c, 'ptCount')?.getAttribute('val') || 0).fill(null);
  for (const p of kids(c, 'pt')) out[+p.getAttribute('idx')] = kid(p, 'v')?.textContent ?? '';
  return out;
}
const richText = (e) => deep(e, 't').map((t) => t.textContent).join('');
const fmt = (v) => (Math.abs(v) >= 1000 ? v.toLocaleString('en-US', { maximumFractionDigits: 1 }) : String(+v.toFixed(4)));

/** Draws the common chart types from the values cached in the file. Returns null for types it does not know. */
export function drawChart(doc, env, W, H) {
  const area = deep(doc, 'plotArea')[0];
  if (!area) return null;
  const sets = kids(area).filter((c) => /Chart$/.test(c.localName));
  if (!sets.length || sets.some((s) => !/^(bar|line|area|pie|doughnut|scatter)(3D)?Chart$/.test(s.localName))) return null;
  const pal = [1, 2, 3, 4, 5, 6].map((i) => css(hexRgb(env.theme.colors[`accent${i}`])));
  const root = svg('svg', { viewBox: `0 0 ${W} ${H}`, width: '100%', height: '100%', 'font-family': '"Segoe UI","Microsoft JhengHei",sans-serif', 'font-size': 12, fill: '#444' });
  const text = (x, y, s, a = {}) => svg('text', { x, y, 'text-anchor': 'middle', ...a }, String(s));
  const chart = deep(doc, 'chart')[0];
  let series = [], idx = 0;
  for (const set of sets) for (const s of kids(set, 'ser')) {
    const kind = set.localName.replace(/3D|Chart/g, ''), sp = kid(s, 'spPr');
    const c = solid(sp, env)?.css || solid(kid(sp, 'ln'), env)?.css || pal[idx % 6];
    series.push({ kind, set, name: cache(kid(s, 'tx')).join(' ') || richText(kid(s, 'tx')) || `數列${idx + 1}`, cat: cache(kid(s, kind === 'scatter' ? 'xVal' : 'cat')), val: cache(kid(s, kind === 'scatter' ? 'yVal' : 'val'), true).map((v) => (v == null || v === '' ? null : +v)), color: c,
      pts: Object.fromEntries(kids(s, 'dPt').map((p) => [kid(p, 'idx')?.getAttribute('val'), solid(kid(p, 'spPr'), env)?.css])) });
    idx++;
  }
  if (!series.length) return null;
  let top = 10, bottom = H - 8;
  const titleEl = kid(chart, 'title'), noTitle = kid(chart, 'autoTitleDeleted')?.getAttribute('val') === '1';
  const title = titleEl ? richText(titleEl) || (series.length === 1 ? series[0].name : '') : (!noTitle && series.length === 1 ? series[0].name : '');
  if (title) { root.append(text(W / 2, top + 14, title, { 'font-size': 16 })); top += 30; }
  const pie = /pie|doughnut/.test(series[0].kind);
  if (kid(chart, 'legend')) {
    const items = pie ? series[0].cat.map((c, i) => [c ?? '', series[0].pts[i] || pal[i % 6]]) : series.map((s) => [s.name, s.color]);
    const wid = (s) => [...String(s)].reduce((a, c) => a + (c > '\u2e80' ? 12 : 6.6), 26);
    let total = items.reduce((a, [n]) => a + wid(n), 0), x = Math.max(4, (W - total) / 2);
    for (const [n, c] of items) { if (x > W - 20) break; root.append(svg('rect', { x, y: bottom - 11, width: 10, height: 10, fill: c }), text(x + 14, bottom - 2, n, { 'text-anchor': 'start' })); x += wid(n); }
    bottom -= 22;
  }
  if (pie) {
    const s = series[0], tot = s.val.reduce((a, v) => a + Math.max(0, v || 0), 0) || 1, cx = W / 2, cy = (top + bottom) / 2, r = Math.max(5, Math.min(W, bottom - top) / 2 - 6), ir = s.kind === 'doughnut' ? r * (+(kid(s.set, 'holeSize')?.getAttribute('val') || 50) / 100) : 0;
    let a = -Math.PI / 2;
    s.val.forEach((v, i) => {
      if (!(v > 0)) return;
      const f = Math.min(v / tot, 0.99999), b = a + f * 2 * Math.PI, P = (R, t) => `${cx + R * Math.cos(t)} ${cy + R * Math.sin(t)}`, big = f > 0.5 ? 1 : 0;
      root.append(svg('path', { d: ir ? `M${P(r, a)}A${r} ${r} 0 ${big} 1 ${P(r, b)}L${P(ir, b)}A${ir} ${ir} 0 ${big} 0 ${P(ir, a)}Z` : `M${cx} ${cy}L${P(r, a)}A${r} ${r} 0 ${big} 1 ${P(r, b)}Z`, fill: s.pts[i] || pal[i % 6], stroke: '#fff' }));
      if (f > 0.04) { const m = (a + b) / 2, R = ir ? (r + ir) / 2 : r * 0.65; root.append(text(cx + R * Math.cos(m), cy + R * Math.sin(m) + 4, `${Math.round(f * 100)}%`, { fill: '#fff' })); }
      a = b;
    });
    return root;
  }
  const bars = series.filter((s) => s.kind === 'bar'), horiz = bars.length && kid(bars[0].set, 'barDir')?.getAttribute('val') === 'bar';
  const grouping = (s) => kid(s.set, 'grouping')?.getAttribute('val') || 'standard';
  const stacked = (s) => /tacked/.test(grouping(s)), pct = series.some((s) => grouping(s) === 'percentStacked');
  const n = Math.max(1, ...series.map((s) => Math.max(s.val.length, s.cat.length))), scatter = series[0].kind === 'scatter';
  if (pct) { const sum = Array.from({ length: n }, (_, i) => series.reduce((a, s) => a + Math.abs(s.val[i] || 0), 0) || 1); series.forEach((s) => { s.val = s.val.map((v, i) => (v == null ? v : (v / sum[i]) * 100)); }); }
  const acc = {}; // stacking offsets per chart set and sign
  for (const s of series) s.base = s.val.map((v, i) => { if (!stacked(s)) return 0; const k = `${s.kind}${i}${(v || 0) < 0}`, b = acc[k] || 0; acc[k] = b + (v || 0); return b; });
  const all = series.flatMap((s) => s.val.map((v, i) => (v || 0) + s.base[i]));
  let lo = Math.min(0, ...all), hi = Math.max(0, ...all); if (hi === lo) hi = lo + 1;
  const nice = (span) => { const p = 10 ** Math.floor(Math.log10(span / 5)); return [1, 2, 2.5, 5, 10].map((k) => k * p).find((k) => span / k <= 6); };
  const step = nice(hi - lo); lo = Math.floor(lo / step) * step; hi = Math.ceil(hi / step - 1e-9) * step;
  const ticks = []; for (let v = lo; v <= hi + step / 1e3; v += step) ticks.push(v);
  const cats = Array.from({ length: n }, (_, i) => series.find((s) => s.cat[i] != null)?.cat[i] ?? i + 1);
  const short = (s, k) => (String(s).length > k ? `${String(s).slice(0, k - 1)}…` : String(s));
  const L = horiz ? Math.min(W * 0.3, 14 + 8 * Math.max(...cats.map((c) => short(c, 12).length))) : 16 + 7 * Math.max(...ticks.map((t) => fmt(t).length)), R = W - 12, T = top + 4, B = bottom - 20;
  const vp = (v) => (horiz ? L + ((v - lo) / (hi - lo)) * (R - L) : B - ((v - lo) / (hi - lo)) * (B - T));
  for (const t of ticks) {
    const q = vp(t);
    root.append(svg('line', horiz ? { x1: q, x2: q, y1: T, y2: B, stroke: '#ddd' } : { x1: L, x2: R, y1: q, y2: q, stroke: '#ddd' }), horiz ? text(q, B + 15, fmt(t)) : text(L - 6, q + 4, fmt(t) + (pct ? '%' : ''), { 'text-anchor': 'end' }));
  }
  if (scatter) {
    const xs = series.flatMap((s) => s.cat.map(Number)), a = Math.min(...xs), b = Math.max(...xs), X = (v) => L + ((v - a) / (b - a || 1)) * (R - L);
    for (const s of series) s.val.forEach((v, i) => v != null && root.append(svg('circle', { cx: X(+s.cat[i]), cy: vp(v), r: 4, fill: s.color })));
    root.append(text(L, B + 15, fmt(a)), text(R - 8, B + 15, fmt(b)));
    return root;
  }
  const band = (horiz ? B - T : R - L) / n, every = Math.ceil(n / Math.max(1, Math.floor((horiz ? B - T : R - L) / (horiz ? 16 : 48))));
  cats.forEach((c, i) => { if (i % every) return; const m = (i + 0.5) * band; root.append(horiz ? text(L - 6, B - m + 4, short(c, 12), { 'text-anchor': 'end' }) : text(L + m, B + 15, short(c, Math.max(4, Math.floor((band * every) / 9))))); });
  const groups = bars.length && stacked(bars[0]) ? 1 : bars.length, gap = +(bars.length && kid(bars[0].set, 'gapWidth')?.getAttribute('val') || 150) / 100, bw = band / (groups + gap);
  for (const s of series.filter((q) => q.kind === 'area')) {
    const P = s.val.map((v, i) => [L + (n > 1 ? i / (n - 1) : 0.5) * (R - L), vp((v || 0) + s.base[i]), vp(s.base[i])]);
    root.append(svg('path', { d: `M${P.map((p) => `${p[0]} ${p[1]}`).join('L')}L${P.reverse().map((p) => `${p[0]} ${p[2]}`).join('L')}Z`, fill: s.color, 'fill-opacity': 0.8 }));
  }
  bars.forEach((s, k) => s.val.forEach((v, i) => {
    if (v == null) return;
    const off = i * band + (band - bw * groups) / 2 + (groups === 1 ? 0 : k * bw), a = vp(s.base[i]), b = vp(s.base[i] + v);
    root.append(svg('rect', horiz ? { x: Math.min(a, b), width: Math.abs(b - a), y: B - off - bw, height: bw } : { x: L + off, width: bw, y: Math.min(a, b), height: Math.abs(b - a) }));
    root.lastChild.setAttribute('fill', s.pts[i] || s.color);
  }));
  for (const s of series.filter((q) => q.kind === 'line')) {
    let d = '', pen = false;
    s.val.forEach((v, i) => { if (v == null) { pen = false; return; } d += `${pen ? 'L' : 'M'}${L + (i + 0.5) * band} ${vp(v + s.base[i])}`; pen = true; });
    root.append(svg('path', { d, fill: 'none', stroke: s.color, 'stroke-width': 2.5, 'stroke-linejoin': 'round' }));
  }
  root.append(svg('line', horiz ? { x1: vp(0), x2: vp(0), y1: T, y2: B, stroke: '#888' } : { x1: L, x2: R, y1: vp(0), y2: vp(0), stroke: '#888' }));
  return root;
}
