import * as FX from '@formulajs/formulajs';
import SSF from 'ssf';

export class XlError { constructor(code) { this.error = code; } toString() { return this.error; } }
export const E = Object.fromEntries(['#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!', '#SPILL!', '#CALC!'].map((c) => [c, new XlError(c)]));
export class Unsupported extends Error {}
export class SyntaxErr extends Error {}

/* ---------- references ---------- */
export const colName = (c) => { let s = ''; for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };
export const colIndex = (s) => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
export const addr = (r, c) => colName(c) + (r + 1);
export const MAXR = 1048576, MAXC = 16384;
export function parseRef(s) { // -> {r0,c0,r1,c1} plus $ flags
  const m = /^(\$?)([A-Z]{1,3})?(\$?)(\d+)?(?::(\$?)([A-Z]{1,3})?(\$?)(\d+)?)?$/i.exec(s);
  if (!m) return null;
  // "$5:$6": the first $ belongs to the row when there is no column
  const a = { cA: !!m[1] && !!m[2], c: m[2] ? colIndex(m[2]) : null, rA: !!m[3] || (!!m[1] && !m[2]), r: m[4] ? +m[4] - 1 : null };
  const b = m[6] || m[8] ? { cA: !!m[5] && !!m[6], c: m[6] ? colIndex(m[6]) : null, rA: !!m[7] || (!!m[5] && !m[6]), r: m[8] ? +m[8] - 1 : null } : null;
  return { a, b, r0: a.r ?? 0, c0: a.c ?? 0, r1: b ? b.r ?? MAXR - 1 : a.r ?? 0, c1: b ? b.c ?? MAXC - 1 : a.c ?? 0 };
}
const REF = /("(?:[^"]|"")*")|((?:'(?:[^']|'')+'|[\p{L}_\\][\p{L}\p{N}_.\\]*)!)?((?<![\p{L}\p{N}_.$[\]])(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)(?![\p{L}\p{N}_.(!]))/giu;
/** Rewrites every A1-style reference. cb(sheetName|null, refText, prefixText) returns the replacement (without prefix). */
export function mapRefs(f, cb) {
  return f.replace(REF, (all, str, sheet, ref) => {
    if (str || !ref) return all;
    const p = parseRef(ref); if (!p || p.r1 >= MAXR || p.c1 >= MAXC) return all;
    const out = cb(sheet ? unquote(sheet.slice(0, -1)) : null, p, sheet || '');
    return out === null ? all : out;
  });
}
export const unquote = (s) => (s.startsWith("'") ? s.slice(1, -1).replaceAll("''", "'") : s);
export const quoteSheet = (s) => (/^[\p{L}_][\p{L}\p{N}_]*$/u.test(s) && !/^[A-Z]{1,3}\d+$/i.test(s) ? s : `'${s.replaceAll("'", "''")}'`);
const part = (q) => `${q.c != null ? (q.cA ? '$' : '') + colName(q.c) : ''}${q.r != null ? (q.rA ? '$' : '') + (q.r + 1) : ''}`;
const show = (p) => part(p.a) + (p.b ? `:${part(p.b)}` : '');
/** Relative copy: moves the non-$ parts. */
export function translate(f, dr, dc) {
  return mapRefs(f, (_s, p, pre) => {
    for (const q of [p.a, p.b]) if (q) { if (q.r != null && !q.rA) q.r += dr; if (q.c != null && !q.cA) q.c += dc; if (q.r < 0 || q.c < 0 || q.r >= MAXR || q.c >= MAXC) return `${pre}#REF!`; }
    return pre + show(p);
  });
}
/** New [start,end] after inserting (n>0) or deleting (n<0) |n| lines at `at`; null when fully deleted. */
export function shiftSpan(a, b, at, n) {
  if (n > 0) return [a >= at ? a + n : a, b >= at ? b + n : b];
  const end = at - n; if (a >= at && b < end) return null;
  return [a >= end ? a + n : a >= at ? at : a, b >= end ? b + n : b >= at ? at - 1 : b];
}
export function shiftRefs(f, own, target, axis, at, n) {
  return mapRefs(f, (s, p, pre) => {
    if ((s ?? own).toLowerCase() !== target.toLowerCase()) return null;
    const k = axis; if (p.a[k] == null) return null;
    const v = shiftSpan(p.a[k], p.b ? p.b[k] : p.a[k], at, n); if (!v) return `${pre}#REF!`;
    p.a[k] = v[0]; if (p.b) p.b[k] = Math.min(v[1], (k === 'r' ? MAXR : MAXC) - 1);
    return pre + show(p);
  });
}
export const renameInFormula = (f, from, to) => f.replace(/("(?:[^"]|"")*")|('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!/gu, (all, str, s) => (str ? all : unquote(s).toLowerCase() === from.toLowerCase() ? `${quoteSheet(to)}!` : all));

/* ---------- parser ---------- */
const TOK = /\s+|"(?:[^"]|"")*"|#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!)|(?:(?:'(?:[^']|'')+'|[\p{L}_\\][\p{L}\p{N}_.\\]*)!)?(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)(?![\p{L}\p{N}_.(!])|(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?|(?:(?:'(?:[^']|'')+'|[\p{L}_\\][\p{L}\p{N}_.\\]*)!)?[\p{L}_\\][\p{L}\p{N}_.\\]*|<>|<=|>=|[-+*/^&=<>%(),;{}:@]/giuy;
const cache = new Map();
export function parse(src) {
  if (cache.has(src)) return cache.get(src);
  const t = []; TOK.lastIndex = 0;
  while (TOK.lastIndex < src.length) { const at = TOK.lastIndex, m = TOK.exec(src); if (!m) { if (src[at] === '[' || /\[/.test(src)) throw new Unsupported('table reference'); throw new SyntaxErr(`看不懂「${src.slice(at, at + 10)}」`); } if (m[0].trim()) t.push(m[0]); }
  let i = 0; const peek = () => t[i], need = (x) => { if (t[i++] !== x) throw new SyntaxErr(`缺少「${x}」`); };
  const LV = [['=', '<>', '<', '>', '<=', '>='], ['&'], ['+', '-'], ['*', '/'], ['^']];
  const bin = (l) => { if (l === LV.length) return unary(); let a = bin(l + 1); while (LV[l].includes(peek())) { const op = t[i++]; a = { k: 'op', op, a, b: bin(l + 1) }; } return a; };
  const unary = () => { const p = peek(); if (p === '-' || p === '+') { i++; const a = unary(); return p === '-' ? { k: 'neg', a } : a; } if (p === '@') { i++; return unary(); } let a = atom(); while (peek() === '%') { i++; a = { k: 'pct', a }; } return a; };
  const atom = () => {
    const x = t[i++]; if (x === undefined) throw new SyntaxErr('公式不完整');
    if (x === '(') { const a = bin(0); if (peek() === ',') throw new Unsupported('union'); need(')'); return a; }
    if (x === '{') { const rows = [[]]; for (;;) { const a = unary(); rows.at(-1).push(ev(a)); const s = t[i++]; if (s === '}') break; if (s === ';') rows.push([]); else if (s !== ',') throw new SyntaxErr('陣列格式不正確'); } return { k: 'arr', v: rows }; }
    if (x[0] === '"') return { k: 'v', v: x.slice(1, -1).replaceAll('""', '"') };
    if (x[0] === '#') return { k: 'v', v: E[x.toUpperCase()] };
    const bang = x.lastIndexOf('!'), sheet = bang > 0 ? unquote(x.slice(0, bang)) : null, name = bang > 0 ? x.slice(bang + 1) : x;
    if (/^[\d.]/.test(name) && !name.includes(':')) return { k: 'v', v: +name };
    if (peek() === '(') { i++; const args = []; if (peek() === ')') i++; else for (;;) { args.push(peek() === ',' || peek() === ')' ? { k: 'v', v: null, miss: true } : bin(0)); const s = t[i++]; if (s === ')') break; if (s !== ',') throw new SyntaxErr('缺少「)」'); } return { k: 'fn', name: name.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, ''), args }; }
    const r = /\d|:/.test(name) && parseRef(name); if (r && r.r1 < MAXR && r.c1 < MAXC) { if (peek() === ':') throw new Unsupported('dynamic range'); return { k: 'ref', sheet, r0: Math.min(r.r0, r.r1), r1: Math.max(r.r0, r.r1), c0: Math.min(r.c0, r.c1), c1: Math.max(r.c0, r.c1) }; }
    if (/^TRUE$/i.test(name)) return { k: 'v', v: true }; if (/^FALSE$/i.test(name)) return { k: 'v', v: false };
    if (!/^[\p{L}_\\]/u.test(name)) throw new SyntaxErr(`「${name}」的位置不正確`);
    return { k: 'name', sheet, name };
  };
  const ev = (a) => (a.k === 'v' ? a.v : a.k === 'neg' ? -ev(a.a) : (() => { throw new SyntaxErr('陣列只能包含常數'); })());
  if (!t.length) throw new SyntaxErr('公式是空的');
  const ast = bin(0); if (i < t.length) throw new SyntaxErr(`「${t[i]}」的位置不正確`);
  if (cache.size > 20000) cache.clear(); cache.set(src, ast); return ast;
}

/* ---------- evaluation ---------- */
const isErr = (v) => v instanceof XlError;
class Fail extends Error { constructor(e) { super(e.error); this.e = e; } }
const chk = (v) => { if (isErr(v)) throw new Fail(v); return v; };
const numParse = (s) => { const x = s.trim().replace(/,/g, ''); if (x === '') return NaN; if (/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?%$/i.test(x)) return parseFloat(x) / 100; if (/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(x)) return +x; const d = parseDate(x); return d ? d.v : NaN; };
export const toNum = (v) => { chk(v); if (v == null) return 0; if (typeof v === 'number') return v; if (typeof v === 'boolean') return +v; const n = numParse(v); if (Number.isNaN(n)) throw new Fail(E['#VALUE!']); return n; };
export const toStr = (v) => { chk(v); return v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? SSF.format('General', v) : String(v); };
const toBool = (v) => { chk(v); if (typeof v === 'string') { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; throw new Fail(E['#VALUE!']); } return !!v; };
const DAY = 86400000, BASE = Date.UTC(1899, 11, 30);
export const serial = (y, m, d) => { const dt = new Date(0); dt.setUTCFullYear(y, m - 1, d); const s = Math.round((dt - BASE) / DAY); return s < 61 ? s - 1 : s; };
export const ymd = (n) => { const s = Math.floor(n), d = new Date(BASE + (s < 60 ? s + 1 : s) * DAY); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate(), d.getUTCDay()]; };
export function parseDate(s) {
  let m = /^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(s); if (m && +m[2] >= 1 && +m[2] <= 12 && +m[3] >= 1 && +m[3] <= 31) return { v: serial(+m[1], +m[2], +m[3]) + (m[4] ? (+m[4] * 3600 + +m[5] * 60 + +(m[6] || 0)) / 86400 : 0), fmt: m[4] ? 22 : 14 };
  m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(s); if (m && +m[2] < 60) return { v: (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400, fmt: m[3] ? 21 : 20 };
  return null;
}
const rank = (v) => (typeof v === 'boolean' ? 3 : typeof v === 'string' ? 2 : 1);
export function compare(a, b) {
  if (a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0; if (b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (rank(a) !== rank(b)) return rank(a) - rank(b); if (typeof a === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); } return a < b ? -1 : a > b ? 1 : 0;
}
const wild = (p) => new RegExp(`^${p.replace(/~([*?~])|([.+^${}()|[\]\\])|(\*)|(\?)/g, (_, e, s, st, q) => (e ? `\\${e}` : s ? `\\${s}` : st ? '[\\s\\S]*' : q ? '[\\s\\S]' : _))}$`, 'i');
function criterion(c) {
  chk(c); if (typeof c !== 'string') return (v) => v != null && typeof v === typeof c && v === c;
  const m = /^(<>|<=|>=|=|<|>)?([\s\S]*)$/.exec(c), op = m[1] || '=', n = numParse(m[2]);
  if (!Number.isNaN(n)) return (v) => { if (op === '<>') return v !== n; const q = typeof v === 'string' ? numParse(v) : v; if (typeof q !== 'number' || Number.isNaN(q) || (typeof v === 'string' && op !== '=')) return false; return { '=': q === n, '<': q < n, '>': q > n, '<=': q <= n, '>=': q >= n }[op]; };
  if (op === '=' || op === '<>') { if (m[2] === '') return (v) => (op === '=') === (v == null || v === ''); const re = wild(m[2]); return (v) => (typeof v === 'string' && re.test(v)) === (op === '='); }
  return (v) => typeof v === 'string' && { '<': compare(v, m[2]) < 0, '>': compare(v, m[2]) > 0, '<=': compare(v, m[2]) <= 0, '>=': compare(v, m[2]) >= 0 }[op];
}
class Range { constructor(ctx, n, sheet) { Object.assign(this, { ctx, sheet, r0: n.r0, c0: n.c0, r1: n.r1, c1: n.c1 }); } get rows() { return this.r1 - this.r0 + 1; } get cols() { return this.c1 - this.c0 + 1; }
  /** Whole-row and whole-column references are cut to the used area. */
  get v() { return (this._v ??= this.ctx.range(this.sheet, this)); } at(r, c) { return this.ctx.cell(this.sheet, this.r0 + r, this.c0 + c); } }
const mat = (x) => (x instanceof Range ? x.v : Array.isArray(x) ? x : [[x]]);
const flat = (x) => mat(x).flat();
/** Numbers as SUM & co. see them: text and booleans inside ranges are skipped, typed directly they count. */
const nums = (args) => { const o = []; for (const a of args) if (a instanceof Range || Array.isArray(a)) { for (const v of flat(a)) { chk(v); if (typeof v === 'number') o.push(v); } } else if (a !== null) o.push(toNum(a)); return o; };
const one = (x, ctx) => { if (x instanceof Range) { if (x.rows === 1 && x.cols === 1) return x.at(0, 0); if (x.cols === 1 && ctx.r >= x.r0 && ctx.r <= x.r1) return x.at(ctx.r - x.r0, 0); if (x.rows === 1 && ctx.c >= x.c0 && ctx.c <= x.c1) return x.at(0, ctx.c - x.c0); throw new Unsupported('array'); } return Array.isArray(x) ? x[0][0] : x; };
const round = (n, d, f) => { const p = 10 ** Math.trunc(d), s = Math.sign(n) || 1, x = Math.abs(n) * p; return (s * f(+x.toPrecision(15))) / p; };
const div = (a, b) => { if (!b) throw new Fail(E['#DIV/0!']); return a / b; };
const avg = (l) => div(l.reduce((a, b) => a + b, 0), l.length);
const variance = (l, k) => { const m = avg(l); return div(l.reduce((a, b) => a + (b - m) ** 2, 0), l.length - k); };
const pick = (l, k) => { if (!(k >= 1 && k <= l.length)) throw new Fail(E['#NUM!']); return l[Math.trunc(k) - 1]; };
const pctl = (l, k) => { l.sort((a, b) => a - b); if (!l.length || k < 0 || k > 1) throw new Fail(E['#NUM!']); const p = k * (l.length - 1), i = Math.floor(p); return l[i] + (p - i) * ((l[i + 1] ?? l[i]) - l[i]); };
const ifs = (pairs) => { const [first] = pairs, tests = []; for (let i = 0; i < pairs.length; i += 2) tests.push([flat(pairs[i]), criterion(pairs[i + 1])]); const n = flat(first).length; if (tests.some(([v]) => v.length !== n)) throw new Fail(E['#VALUE!']); const o = []; for (let i = 0; i < n; i++) if (tests.every(([v, t]) => t(v[i]))) o.push(i); return o; };
const sumRange = (r, like) => (r instanceof Range && like instanceof Range && (r.rows !== like.rows || r.cols !== like.cols) ? new Range(r.ctx, { r0: r.r0, c0: r.c0, r1: r.r0 + like.rows - 1, c1: r.c0 + like.cols - 1 }, r.sheet) : r);
function lookup(v, list, mode) { // 0 exact, 1 last <=, -1 last >=
  chk(v); if (mode === 0) { const re = typeof v === 'string' && /[*?~]/.test(v) ? wild(v) : null; return list.findIndex((x) => x != null && !isErr(x) && (re ? typeof x === 'string' && re.test(x) : rank(x) === rank(v) && compare(x, v) === 0)); }
  let at = -1; for (let i = 0; i < list.length; i++) { const x = list[i]; if (x == null || isErr(x) || rank(x) !== rank(v)) continue; const c = compare(x, v) * mode; if (c <= 0) at = i; else break; } return at;
}
const found = (i) => { if (i < 0) throw new Fail(E['#N/A']); return i; };
const addMonths = (n, k) => { const [y, m, d] = ymd(n), t = m - 1 + Math.trunc(k), last = new Date(Date.UTC(y, t + 1, 0)).getUTCDate(), q = new Date(Date.UTC(y, t, 1)); return serial(q.getUTCFullYear(), q.getUTCMonth() + 1, Math.min(d, last)); };
const now = () => { const d = new Date(); return serial(d.getFullYear(), d.getMonth() + 1, d.getDate()) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; };

// S: arguments arrive as single values.  R: arguments arrive raw (ranges stay ranges).
const S = {
  ABS: (x) => Math.abs(toNum(x)), INT: (x) => Math.floor(toNum(x)), SQRT: (x) => { const n = toNum(x); if (n < 0) throw new Fail(E['#NUM!']); return Math.sqrt(n); }, SIGN: (x) => Math.sign(toNum(x)), EXP: (x) => Math.exp(toNum(x)), LN: (x) => logOf(toNum(x)), LOG10: (x) => logOf(toNum(x)) / Math.LN10, LOG: (x, b = 10) => (toNum(b) === 10 ? Math.log10(posNum(x)) : logOf(toNum(x)) / logOf(toNum(b))), PI: () => Math.PI, RAND: () => Math.random(), RANDBETWEEN: (a, b) => { a = Math.ceil(toNum(a)); return a + Math.floor(Math.random() * (Math.floor(toNum(b)) - a + 1)); },
  ROUND: (x, d = 0) => round(toNum(x), toNum(d), Math.round), ROUNDUP: (x, d = 0) => round(toNum(x), toNum(d), Math.ceil), ROUNDDOWN: (x, d = 0) => round(toNum(x), toNum(d), Math.floor), TRUNC: (x, d = 0) => round(toNum(x), toNum(d), Math.floor), MOD: (a, b) => { a = toNum(a); b = toNum(b); return a - b * Math.floor(div(a, b)); }, POWER: (a, b) => fin(toNum(a) ** toNum(b)), QUOTIENT: (a, b) => Math.trunc(div(toNum(a), toNum(b))),
  CEILING: (x, s = 1) => { s = toNum(s); return s ? +(Math.ceil(+(toNum(x) / s).toPrecision(15)) * s).toPrecision(15) : 0; }, FLOOR: (x, s = 1) => { s = toNum(s); return +(Math.floor(+div(toNum(x), s).toPrecision(15)) * s).toPrecision(15); }, SIN: (x) => Math.sin(toNum(x)), COS: (x) => Math.cos(toNum(x)), TAN: (x) => Math.tan(toNum(x)), RADIANS: (x) => (toNum(x) * Math.PI) / 180, DEGREES: (x) => (toNum(x) * 180) / Math.PI,
  LEN: (s) => toStr(s).length, LEFT: (s, n = 1) => toStr(s).slice(0, neg(n)), RIGHT: (s, n = 1) => { n = neg(n); return n ? toStr(s).slice(-n) : ''; }, MID: (s, a, n) => { a = toNum(a); if (a < 1) throw new Fail(E['#VALUE!']); return toStr(s).slice(Math.trunc(a) - 1, Math.trunc(a) - 1 + neg(n)); }, UPPER: (s) => toStr(s).toUpperCase(), LOWER: (s) => toStr(s).toLowerCase(), PROPER: (s) => toStr(s).toLowerCase().replace(/\p{L}+/gu, (w) => w[0].toUpperCase() + w.slice(1)), TRIM: (s) => toStr(s).replace(/ +/g, ' ').replace(/^ | $/g, ''), REPT: (s, n) => toStr(s).repeat(neg(n)), EXACT: (a, b) => toStr(a) === toStr(b), CHAR: (n) => String.fromCharCode(toNum(n)), UNICHAR: (n) => String.fromCodePoint(toNum(n)), CODE: (s) => toStr(s).charCodeAt(0),
  FIND: (a, b, n = 1) => { const i = toStr(b).indexOf(toStr(a), toNum(n) - 1); if (i < 0) throw new Fail(E['#VALUE!']); return i + 1; }, SEARCH: (a, b, n = 1) => { const re = new RegExp(wild(toStr(a)).source.slice(1, -1), 'i'), k = toNum(n) - 1, i = toStr(b).slice(k).search(re); if (i < 0) throw new Fail(E['#VALUE!']); return i + k + 1; },
  SUBSTITUTE: (s, a, b, n) => { s = toStr(s); a = toStr(a); b = toStr(b); if (!a) return s; if (n == null) return s.replaceAll(a, () => b); let i = -1; for (let k = toNum(n); k > 0; k--) { i = s.indexOf(a, i + 1); if (i < 0) return s; } return s.slice(0, i) + b + s.slice(i + a.length); }, REPLACE: (s, a, n, b) => { s = toStr(s); a = toNum(a) - 1; return s.slice(0, a) + toStr(b) + s.slice(a + toNum(n)); },
  TEXT: (v, f) => { chk(v); if (typeof v === 'string') { const n = numParse(v); if (Number.isNaN(n)) return v; v = n; } return SSF.format(toStr(f), v ?? 0); }, VALUE: (v) => toNum(v), NUMBERVALUE: (v) => toNum(v), T: (v) => (typeof v === 'string' ? v : ''), N: (v) => { chk(v); return typeof v === 'number' ? v : v === true ? 1 : 0; }, HYPERLINK: (u, t) => t ?? u,
  DATE: (y, m, d) => { y = toNum(y); return serial(y < 1900 ? y + 1900 : y, toNum(m), toNum(d)); }, YEAR: (n) => ymd(toNum(n))[0], MONTH: (n) => ymd(toNum(n))[1], DAY: (n) => ymd(toNum(n))[2], TODAY: () => Math.floor(now()), NOW: () => now(), WEEKDAY: (n, t = 1) => { const d = ymd(toNum(n))[3]; t = toNum(t); return t === 1 ? d + 1 : t === 2 ? ((d + 6) % 7) + 1 : t === 3 ? (d + 6) % 7 : unsupported('WEEKDAY'); }, HOUR: (n) => Math.floor(secs(n) / 3600), MINUTE: (n) => Math.floor(secs(n) / 60) % 60, SECOND: (n) => secs(n) % 60, TIME: (a, b, c) => ((toNum(a) * 3600 + toNum(b) * 60 + toNum(c)) / 86400) % 1, EDATE: (n, k) => addMonths(toNum(n), toNum(k)), EOMONTH: (n, k) => { const [y, m] = ymd(addMonths(toNum(n), toNum(k))); return serial(y, m + 1, 0); }, DAYS: (a, b) => Math.floor(toNum(a)) - Math.floor(toNum(b)), DATEVALUE: (s) => Math.floor(toNum(s)),
  DATEDIF: (a, b, u) => { a = toNum(a); b = toNum(b); if (a > b) throw new Fail(E['#NUM!']); const [y, m, d] = ymd(a), [Y, M, D] = ymd(b), mo = (Y - y) * 12 + M - m - (D < d ? 1 : 0); u = toStr(u).toUpperCase(); return u === 'D' ? Math.floor(b) - Math.floor(a) : u === 'M' ? mo : u === 'Y' ? Math.floor(mo / 12) : u === 'YM' ? mo % 12 : unsupported('DATEDIF'); },
  NOT: (x) => !toBool(x), TRUE: () => true, FALSE: () => false, NA: () => E['#N/A'], ISBLANK: (v) => v == null, ISNUMBER: (v) => typeof v === 'number', ISTEXT: (v) => typeof v === 'string', ISNONTEXT: (v) => typeof v !== 'string', ISLOGICAL: (v) => typeof v === 'boolean', ISERROR: (v) => isErr(v), ISERR: (v) => isErr(v) && v.error !== '#N/A', ISNA: (v) => isErr(v) && v.error === '#N/A', ISEVEN: (v) => Math.trunc(toNum(v)) % 2 === 0, ISODD: (v) => Math.trunc(toNum(v)) % 2 !== 0,
};
const logOf = (n) => { if (n <= 0) throw new Fail(E['#NUM!']); return Math.log(n); }, posNum = (x) => { const n = toNum(x); if (n <= 0) throw new Fail(E['#NUM!']); return n; };
const neg = (n) => { n = Math.trunc(toNum(n)); if (n < 0) throw new Fail(E['#VALUE!']); return n; }, fin = (n) => { if (!Number.isFinite(n)) throw new Fail(E['#NUM!']); return n; };
const secs = (n) => { const x = toNum(n); return Math.round((x - Math.floor(x)) * 86400) % 86400; }, unsupported = (n) => { throw new Unsupported(n); };
const R = {
  SUM: (...a) => +nums(a).reduce((x, y) => x + y, 0).toPrecision(15), PRODUCT: (...a) => nums(a).reduce((x, y) => x * y, 1), AVERAGE: (...a) => avg(nums(a)), MAX: (...a) => nums(a).reduce((x, y) => (x > y ? x : y), -Infinity).valueOf() || 0, MIN: (...a) => { const l = nums(a); return l.length ? l.reduce((x, y) => (x < y ? x : y)) : 0; }, COUNT: (...a) => a.reduce((n, x) => n + (x instanceof Range || Array.isArray(x) ? flat(x).filter((v) => typeof v === 'number').length : typeof x === 'number' || (typeof x === 'string' && !Number.isNaN(numParse(x))) ? 1 : 0), 0), COUNTA: (...a) => a.flatMap(flat).filter((v) => v != null).length, COUNTBLANK: (a) => (a instanceof Range ? a.rows * a.cols - flat(a).filter((v) => v != null && v !== '').length : 0),
  MEDIAN: (...a) => pctl(nums(a), 0.5), 'STDEV.S': (...a) => Math.sqrt(variance(nums(a), 1)), 'STDEV.P': (...a) => Math.sqrt(variance(nums(a), 0)), 'VAR.S': (...a) => variance(nums(a), 1), 'VAR.P': (...a) => variance(nums(a), 0), 'PERCENTILE.INC': (a, k) => pctl(nums([a]), toNum(k)), 'QUARTILE.INC': (a, k) => pctl(nums([a]), toNum(k) / 4), LARGE: (a, k) => pick(nums([a]).sort((x, y) => y - x), toNum(k)), SMALL: (a, k) => pick(nums([a]).sort((x, y) => x - y), toNum(k)), 'RANK.EQ': (v, a, o) => { const l = nums([a]), n = toNum(v); if (!l.includes(n)) throw new Fail(E['#N/A']); return 1 + l.filter((x) => (toNum(o ?? 0) ? x < n : x > n)).length; }, 'MODE.SNGL': (...a) => { const m = new Map(); let best = null, c = 1; for (const v of nums(a)) { const k = (m.get(v) || 0) + 1; m.set(v, k); if (k > c) { c = k; best = v; } } if (best === null) throw new Fail(E['#N/A']); return best; },
  SUMSQ: (...a) => nums(a).reduce((x, y) => x + y * y, 0), SUMPRODUCT: (...a) => { const m = a.map(flat); if (m.some((l) => l.length !== m[0].length)) throw new Fail(E['#VALUE!']); return m[0].reduce((s, _, i) => s + m.reduce((p, l) => { const v = chk(l[i]); return p * (typeof v === 'number' ? v : 0); }, 1), 0); },
  SUMIF: (r, c, s) => { const v = flat(sumRange(s ?? r, r)); return ifs([r, c]).reduce((t, i) => t + (typeof chk(v[i]) === 'number' ? v[i] : 0), 0); }, COUNTIF: (r, c) => ifs([r, c]).length, AVERAGEIF: (r, c, s) => { const v = flat(sumRange(s ?? r, r)); return avg(ifs([r, c]).map((i) => v[i]).filter((x) => typeof x === 'number')); },
  SUMIFS: (s, ...p) => { const v = flat(s); return ifs(p).reduce((t, i) => t + (typeof chk(v[i]) === 'number' ? v[i] : 0), 0); }, COUNTIFS: (...p) => ifs(p).length, AVERAGEIFS: (s, ...p) => { const v = flat(s); return avg(ifs(p).map((i) => v[i]).filter((x) => typeof x === 'number')); }, MAXIFS: (s, ...p) => { const v = flat(s); return Math.max(0, ...ifs(p).map((i) => v[i]).filter((x) => typeof x === 'number')); }, MINIFS: (s, ...p) => { const v = flat(s), l = ifs(p).map((i) => v[i]).filter((x) => typeof x === 'number'); return l.length ? Math.min(...l) : 0; },
  VLOOKUP: (v, t, c, m = true) => { const M = mat(t), k = toNum(c); if (k < 1) throw new Fail(E['#VALUE!']); if (k > (t.cols ?? M[0].length)) throw new Fail(E['#REF!']); return M[found(lookup(v, M.map((r) => r[0]), toBool(m) ? 1 : 0))][k - 1]; }, HLOOKUP: (v, t, c, m = true) => { const M = mat(t), k = toNum(c); if (k > (t.rows ?? M.length)) throw new Fail(E['#REF!']); return (M[k - 1] ?? [])[found(lookup(v, M[0], toBool(m) ? 1 : 0))]; }, LOOKUP: (v, a, b) => flat(b ?? a)[found(lookup(v, flat(a), 1))],
  XLOOKUP: (v, a, b, none, m = 0, dir = 1) => { if (toNum(m) !== 0 && toNum(m) !== 2) unsupported('XLOOKUP'); let l = flat(a); const n = l.length; if (toNum(dir) === -1) l = l.slice().reverse(); let i = lookup(v, l, 0); if (i < 0) { if (none != null) return none; throw new Fail(E['#N/A']); } if (toNum(dir) === -1) i = n - 1 - i; const M = mat(b); if (M.length > 1 && M[0].length > 1) unsupported('XLOOKUP'); return flat(b)[i]; }, MATCH: (v, a, m = 1) => { m = toNum(m); return found(lookup(v, flat(a), Math.sign(m))) + 1; },
  INDEX: (a, r, c) => { r = r == null ? 0 : toNum(r); c = c == null ? 0 : toNum(c); const rows = a.rows ?? mat(a).length, cols = a.cols ?? mat(a)[0].length; if (rows === 1 && !c) { c = r; r = 1; } else if (cols === 1 && !c) c = 1; if (r < 0 || c < 0 || r > rows || c > cols) throw new Fail(E['#REF!']); if (a instanceof Range) return new Range(a.ctx, { r0: r ? a.r0 + r - 1 : a.r0, r1: r ? a.r0 + r - 1 : a.r1, c0: c ? a.c0 + c - 1 : a.c0, c1: c ? a.c0 + c - 1 : a.c1 }, a.sheet); if (!r || !c) unsupported('INDEX'); return mat(a)[r - 1][c - 1]; },
  ROWS: (a) => a.rows ?? mat(a).length, COLUMNS: (a) => a.cols ?? mat(a)[0].length, AND: (...a) => logic(a).every(Boolean), OR: (...a) => logic(a).some(Boolean), XOR: (...a) => logic(a).filter(Boolean).length % 2 === 1, CONCATENATE: (...a) => a.map((x) => toStr(Array.isArray(x) || x instanceof Range ? flat(x)[0] : x)).join(''), CONCAT: (...a) => a.flatMap(flat).map(toStr).join(''), TEXTJOIN: (d, skip, ...a) => { const l = a.flatMap(flat).map(toStr); return (toBool(skip) ? l.filter((x) => x !== '') : l).join(toStr(d)); }, SUBTOTAL: (f, ...a) => { const n = toNum(f) % 100, k = { 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 9: 'SUM' }[n]; if (!k || a.some((x) => x instanceof Range && x.ctx.special(x))) unsupported('SUBTOTAL'); return R[k](...a); },
};
R.MAX = (...a) => { const l = nums(a); return l.length ? l.reduce((x, y) => (x > y ? x : y)) : 0; };
const logic = (a) => a.flatMap((x) => (x instanceof Range || Array.isArray(x) ? flat(x).filter((v) => { chk(v); return typeof v === 'boolean' || typeof v === 'number'; }) : [toBool(x)]));
for (const [a, b] of [['STDEV', 'STDEV.S'], ['STDEVP', 'STDEV.P'], ['VAR', 'VAR.S'], ['VARP', 'VAR.P'], ['PERCENTILE', 'PERCENTILE.INC'], ['QUARTILE', 'QUARTILE.INC'], ['RANK', 'RANK.EQ'], ['MODE', 'MODE.SNGL']]) R[a] = R[b];
S['CEILING.MATH'] = S.CEILING; S['FLOOR.MATH'] = S.FLOOR;
const VIA_LIB = new Set('PMT FV PV NPER RATE IPMT PPMT NPV IRR SLN DB DDB CUMIPMT CUMPRINC EFFECT NOMINAL FACT COMBIN PERMUT GCD LCM ASIN ACOS ATAN ATAN2 SINH COSH TANH CORREL SLOPE INTERCEPT RSQ GEOMEAN HARMEAN AVEDEV DEVSQ NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV ROMAN ARABIC BIN2DEC DEC2BIN HEX2DEC DEC2HEX EVEN ODD MROUND'.split(' '));
export const isKnown = (n) => n in S || n in R || VIA_LIB.has(n) || /^(IF|IFS|IFERROR|IFNA|SWITCH|CHOOSE|ROW|COLUMN)$/.test(n);

/** ctx: {r, c, sheet, cell(sheet,r,c), range(sheet,ref), name(name,sheet)->ast|null, special(range)} */
export function evaluate(ast, ctx) {
  const ev = (n) => {
    switch (n.k) {
      case 'v': return n.v; case 'arr': return n.v;
      case 'ref': return new Range(ctx, n, n.sheet ?? ctx.sheet);
      case 'name': { const a = ctx.name(n.name, n.sheet); if (!a) throw new Fail(E['#NAME?']); return ev(a); }
      case 'neg': return lift(ev(n.a), null, (a) => -toNum(a)); case 'pct': return lift(ev(n.a), null, (a) => toNum(a) / 100);
      case 'op': return lift(ev(n.a), ev(n.b), OPS[n.op]);
      case 'fn': return call(n);
    }
  };
  const val = (n) => { try { return one(ev(n), ctx); } catch (e) { if (e instanceof Fail) return e.e; throw e; } };
  let inArray = 0;
  const lift = (a, b, f) => { // element-wise only inside functions that take arrays, e.g. SUMPRODUCT
    if (inArray && [a, b].some((x) => (x instanceof Range || Array.isArray(x)) && mat(x).flat().length > 1)) {
      const A = mat(a), B = mat(b), rows = Math.max(A.length, B.length), cols = Math.max(A[0].length, B[0].length), g = (M, i, j) => (M[M.length === 1 ? 0 : i] ?? [])[M[0].length === 1 ? 0 : j];
      return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => { try { return f(g(A, i, j), g(B, i, j)); } catch (e) { if (e instanceof Fail) return e.e; throw e; } }));
    }
    return f(one(a, ctx), one(b, ctx));
  };
  const call = ({ name, args }) => {
    switch (name) {
      case 'IF': return toBool(val(args[0])) ? ev(args[1]) : args[2] ? ev(args[2]) : false;
      case 'IFS': for (let i = 0; i + 1 < args.length; i += 2) if (toBool(val(args[i]))) return ev(args[i + 1]); return E['#N/A'];
      case 'IFERROR': { const v = val(args[0]); return isErr(v) ? ev(args[1]) : v; } case 'IFNA': { const v = val(args[0]); return isErr(v) && v.error === '#N/A' ? ev(args[1]) : v; }
      case 'SWITCH': { const v = chk(val(args[0])); let i = 1; for (; i + 1 < args.length; i += 2) if (compare(v, val(args[i])) === 0) return ev(args[i + 1]); return i < args.length ? ev(args[i]) : E['#N/A']; }
      case 'CHOOSE': { const a = args[Math.trunc(toNum(val(args[0])))]; return a && a !== args[0] ? ev(a) : E['#VALUE!']; }
      case 'ROW': case 'COLUMN': { if (!args.length) return name === 'ROW' ? ctx.r + 1 : ctx.c + 1; const r = ev(args[0]); if (!(r instanceof Range)) throw new Fail(E['#VALUE!']); return (name === 'ROW' ? r.r0 : r.c0) + 1; }
    }
    const opt = (l) => l.map((x, i) => (args[i].miss ? undefined : x));
    if (name in S) return S[name](...opt(args.map((a) => val(a))));
    if (name in R) { inArray++; try { return R[name](...opt(args.map((a) => { try { return ev(a); } catch (e) { if (e instanceof Fail) return e.e; throw e; } })).map((x) => (isErr(x) && name !== 'COUNT' && name !== 'COUNTA' ? chk(x) : x))); } finally { inArray--; } }
    if (VIA_LIB.has(name)) { const f = name.split('.').reduce((o, k) => o?.[k], FX); if (!f) throw new Unsupported(name); const r = f(...args.map((a) => { const x = ev(a); return x instanceof Range && (x.rows > 1 || x.cols > 1) ? x.v.map((q) => q.map((v) => chk(v) ?? null)) : chk(one(x, ctx)); })); if (r instanceof Error) return E[r.message] || E['#VALUE!']; return r; }
    throw new Unsupported(name);
  };
  try { const v = one(ev(ast), ctx); return v == null ? 0 : typeof v === 'number' && !Number.isFinite(v) ? E['#NUM!'] : v; } catch (e) { if (e instanceof Fail) return e.e; throw e; }
}
const cmp = (f) => (a, b) => { chk(a); chk(b); return f(compare(a, b)); };
const OPS = { '+': (a, b) => { const x = toNum(a), y = toNum(b), s = x + y; return Math.abs(s) < Math.abs(x) * 1e-15 ? 0 : s; }, '-': (a, b) => { const x = toNum(a), y = toNum(b), s = x - y; return Math.abs(s) < Math.abs(x) * 1e-15 ? 0 : s; }, '*': (a, b) => toNum(a) * toNum(b), '/': (a, b) => div(toNum(a), toNum(b)), '^': (a, b) => fin(toNum(a) ** toNum(b)), '&': (a, b) => toStr(a) + toStr(b), '=': cmp((c) => c === 0), '<>': cmp((c) => c !== 0), '<': cmp((c) => c < 0), '>': cmp((c) => c > 0), '<=': cmp((c) => c <= 0), '>=': cmp((c) => c >= 0) };

/** References a formula reads; `loose` means it cannot be known in advance, so recalculate it on every change. */
export function depsOf(ast, name) {
  const refs = []; let loose = false;
  const walk = (n, depth) => { if (n.k === 'ref') refs.push(n); else if (n.k === 'name') { const a = depth < 8 && name(n.name, n.sheet); a ? walk(a, depth + 1) : (loose = true); } else if (n.k === 'fn') { if (/^(TODAY|NOW|RAND|RANDBETWEEN|OFFSET|INDIRECT)$/.test(n.name)) loose = true; n.args.forEach((a) => walk(a, depth)); } else { if (n.a) walk(n.a, depth); if (n.b) walk(n.b, depth); } };
  walk(ast, 0); return { refs, loose };
}
const NEW_FN = /(?<![\p{L}\p{N}_.])(XLOOKUP|XMATCH|IFS|SWITCH|CONCAT|TEXTJOIN|MAXIFS|MINIFS|IFNA|XOR|DAYS|NUMBERVALUE|UNICHAR|STDEV\.[SP]|VAR\.[SP]|PERCENTILE\.INC|QUARTILE\.INC|RANK\.EQ|MODE\.SNGL|NORM\.(?:S\.)?(?:DIST|INV)|CEILING\.MATH|FLOOR\.MATH|ARABIC)\(/giu;
const outside = (f, fn) => f.replace(/("(?:[^"]|"")*"|'(?:[^']|'')+')|([^"']+)/g, (_, q, t) => (q ? q : fn(t)));
/** Excel stores newer functions with a prefix that people never see. */
export const toFile = (f) => outside(f, (t) => t.replace(NEW_FN, (m) => `_xlfn.${m.toUpperCase()}`));
export const fromFile = (f) => f.replace(/_xlfn\.(_xlws\.)?/gi, '');
export const tidy = (f) => outside(f, (t) => t.replace(/[\p{L}][\p{L}\p{N}_.]*(?=\()/gu, (m) => m.toUpperCase()).replace(/(?<![\p{L}\p{N}_.])\$?[a-z]{1,3}\$?\d+(?![\p{L}\p{N}_.(!])/giu, (m) => m.toUpperCase())).trim();
