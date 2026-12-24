import { createElement } from 'lucide';

/** Tiny DOM builder: h('div.cls', {onclick}, child, ...) */
export function h(tag, props, ...children) {
  if (props instanceof Node || typeof props === 'string' || Array.isArray(props)) { children.unshift(props); props = null; }
  const [name, ...cls] = tag.split('.');
  const el = document.createElement(name || 'div');
  if (cls.length) el.className = cls.join(' ');
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
    else if (k === 'dataset') Object.assign(el.dataset, v);
    else if (k in el && !k.includes('-') && k !== 'list') el[k] = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  el.append(...children.flat(Infinity).filter((c) => c != null && c !== false));
  return el;
}

export function icon(node, size = 18) {
  const s = createElement(node);
  s.setAttribute('width', size); s.setAttribute('height', size);
  s.setAttribute('stroke-width', '1.75'); s.setAttribute('aria-hidden', 'true');
  return s;
}

/** Toolbar button. Keeps focus/selection in the document while clicking. */
export function btn(ic, title, onclick, opts = {}) {
  const b = h('button.tb', { type: 'button', title, 'aria-label': title, onclick, onmousedown: (e) => e.preventDefault() },
    ic ? icon(ic) : null, opts.label ? h('span', opts.label) : null);
  if (opts.cls) b.classList.add(...opts.cls.split(' '));
  b.setOn = (on) => { b.classList.toggle('on', !!on); b.setAttribute('aria-pressed', !!on); };
  return b;
}
export const sep = () => h('span.sep');

export function select(title, options, onchange, cls = '') {
  const s = h('select.sel', { title, 'aria-label': title, onchange: () => onchange(s.value) },
    options.map((o) => h('option', { value: Array.isArray(o) ? o[0] : o }, Array.isArray(o) ? o[1] : String(o))));
  if (cls) s.classList.add(cls);
  s.show = (v) => {
    v = v == null ? '' : String(v);
    if (v && ![...s.options].some((o) => o.value === v)) s.append(h('option', { value: v }, v));
    s.value = v;
  };
  return s;
}

const SWATCHES = ['#000000', '#404040', '#7f7f7f', '#bfbfbf', '#ffffff', '#c00000', '#e53935', '#f57c00', '#fbc02d', '#fff176',
  '#2e7d32', '#81c784', '#00838f', '#0277bd', '#1a56c4', '#90caf9', '#283593', '#6a1b9a', '#ad1457', '#6d4c41'];

export function colorBtn(ic, title, value, onpick, { none } = {}) {
  const bar = h('span.colorbar', { style: { background: value || 'transparent' } });
  const b = btn(ic, title, () => {
    const pick = (c) => { close(); b.value = c; bar.style.background = c || 'transparent'; onpick(c); };
    const custom = h('input', { type: 'color', value: b.value || '#1a56c4', onchange: () => pick(custom.value) });
    const close = popover(b, h('div.swatches',
      SWATCHES.map((c) => h('button.swatch', { type: 'button', title: c, 'aria-label': c, style: { background: c }, onclick: () => pick(c) })),
      none ? h('button.wide', { type: 'button', onclick: () => pick(null) }, none) : null,
      h('label.wide', '自訂色彩', custom)));
  });
  b.append(bar); b.classList.add('color'); b.value = value;
  return b;
}

let closeActive = null;
export function popover(anchor, content, { x, y } = {}) {
  closeActive?.();
  const p = h('div.popover', content);
  document.body.append(p);
  const r = anchor?.getBoundingClientRect() ?? { left: x, bottom: y, top: y };
  p.style.left = `${Math.max(6, Math.min(x ?? r.left, innerWidth - p.offsetWidth - 8))}px`;
  let top = y ?? r.bottom + 4;
  if (top + p.offsetHeight > innerHeight - 8) top = Math.max(6, (y ?? r.top) - p.offsetHeight - 4);
  p.style.top = `${top}px`;
  const away = (e) => { if (!p.contains(e.target)) close(); };
  const esc = (e) => { if (e.key === 'Escape') { e.stopPropagation(); close(); } };
  const close = () => { p.remove(); removeEventListener('mousedown', away, true); removeEventListener('keydown', esc, true); if (closeActive === close) closeActive = null; };
  addEventListener('mousedown', away, true); addEventListener('keydown', esc, true);
  closeActive = close;
  return close;
}

export function menu(anchor, items, pos) {
  const close = popover(anchor, h('div.menu', { role: 'menu' }, items.filter(Boolean).map((it) => it === '-' ? h('hr')
    : h('button', { type: 'button', role: 'menuitem', disabled: !!it.disabled, className: it.danger ? 'danger' : '', onclick: () => { close(); it.run(); } },
      it.icon ? icon(it.icon, 16) : h('span.noicon'), h('span', it.label), it.key ? h('kbd', it.key) : null))), pos);
}

export function toast(msg, kind = 'info') {
  let box = document.querySelector('.toasts');
  if (!box) document.body.append(box = h('div.toasts', { role: 'status', 'aria-live': 'polite' }));
  const t = h('div.toast', { className: `toast ${kind}` }, msg);
  box.append(t);
  setTimeout(() => t.remove(), kind === 'error' ? 8000 : 3500);
}

/** Modal; build(close) returns {body, actions}. Resolves with the value passed to close(). */
export function modal(title, build, { wide } = {}) {
  return new Promise((resolve) => {
    const d = h('dialog.modal', { 'aria-label': title });
    if (wide) d.classList.add('wide');
    let result = null;
    const close = (v = null) => { result = v; d.close(); };
    const { body, actions } = build(close);
    d.append(h('h2', title), h('div.modal-body', body), h('div.modal-actions', actions));
    d.addEventListener('close', () => { d.remove(); resolve(result); });
    d.addEventListener('keydown', (e) => e.stopPropagation());
    document.body.append(d);
    d.showModal();
  });
}

export function prompt(title, { label = '', value = '', type = 'text', ok = '確定' } = {}) {
  return modal(title, (close) => {
    const input = h('input', { type, value, autofocus: true });
    const form = h('form', { onsubmit: (e) => { e.preventDefault(); close(input.value); } }, h('label.field', label, input));
    setTimeout(() => input.select());
    return { body: form, actions: [h('button', { type: 'button', onclick: () => close(null) }, '取消'), h('button.primary', { type: 'button', onclick: () => close(input.value) }, ok)] };
  });
}

export function busy(text) {
  const el = h('div.busy', h('div.busy-box', h('span.spinner'), h('span', text)));
  document.body.append(el);
  return () => el.remove();
}

export const clamp = (v, a, b) => Math.min(b, Math.max(a, v));
export const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
export const nextFrame = () => new Promise((r) => requestAnimationFrame(() => r()));
/** Strips Electron's IPC wrapper so people see only our message. */
export const errText = (e) => String(e?.message || e).replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, '');

export function pickImage() {
  return new Promise((resolve) => {
    const i = h('input', { type: 'file', accept: 'image/png,image/jpeg' });
    i.onchange = async () => {
      const f = i.files[0];
      if (!f) return resolve(null);
      const bytes = new Uint8Array(await f.arrayBuffer());
      const type = bytes[0] === 0x89 ? 'image/png' : bytes[0] === 0xff ? 'image/jpeg' : null;
      if (!type) { toast('只支援 PNG 和 JPG 圖片', 'error'); return resolve(null); }
      const url = URL.createObjectURL(new Blob([bytes], { type }));
      const img = new Image();
      img.onload = () => resolve({ bytes, type, url, w: img.naturalWidth, h: img.naturalHeight });
      img.onerror = () => { toast('無法讀取這張圖片', 'error'); resolve(null); };
      img.src = url;
    };
    i.oncancel = () => resolve(null);
    i.click();
  });
}

/** Find bar shared by editors that search their own model. search(query, step) -> [current, total] */
export function findBar(host, search) {
  const info = h('span');
  const go = (step) => { const [c, t] = search(input.value, step); info.textContent = !input.value ? '' : t ? `${c}/${t}` : '沒有結果'; };
  const input = h('input', { placeholder: '尋找', 'aria-label': '尋找', oninput: debounce(() => go(0), 150), onkeydown: (e) => { e.stopPropagation(); if (e.key === 'Enter') go(e.shiftKey ? -1 : 1); if (e.key === 'Escape') bar.hide(); } });
  const bar = h('div.findbar', input, info, h('button.tb', { type: 'button', onclick: () => go(-1), title: '上一個' }, '↑'), h('button.tb', { type: 'button', onclick: () => go(1), title: '下一個' }, '↓'), h('button.tb', { type: 'button', onclick: () => bar.hide(), title: '關閉' }, '✕'));
  bar.show = () => { bar.hidden = false; input.focus(); input.select(); };
  bar.hide = () => { bar.hidden = true; };
  host.append(bar);
  return bar;
}
