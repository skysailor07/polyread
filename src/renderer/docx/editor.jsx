import { createRef } from 'react';
import { createRoot } from 'react-dom/client';
import { flushSync } from 'react-dom';
import { DocxEditor } from '@eigenpal/docx-editor-react';
import { renderAllPagesNow } from '@eigenpal/docx-editor-core/layout-painter';
import '@eigenpal/docx-editor-react/styles.css';
import zhTW from './zh-TW.json';
import { h } from '../ui.js';

const FONTS = [
  ...[['微軟正黑體', 'Microsoft JhengHei'], ['新細明體', 'PMingLiU'], ['標楷體', 'DFKai-SB'], ['細明體', 'MingLiU']].map(([name, f]) => ({ name, fontFamily: `"${f}", "${name}", sans-serif`, category: 'other' })),
  ...['Arial', 'Calibri', 'Cambria', 'Consolas', 'Georgia', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Verdana'].map((name) => ({ name, fontFamily: `"${name}", sans-serif`, category: 'other' })),
];
const settle = (ms) => new Promise((r) => setTimeout(r, ms));

export default class WordEditor {
  constructor(ctx) {
    this.ctx = ctx; this.ownKeys = true; this.ref = createRef();
    this.el = h('div.dx'); this.host = h('div'); this.el.append(this.host);
    this.root = createRoot(this.host);
  }
  async load(bytes, { chrome = true } = {}) {
    let failed = null;
    const dark = matchMedia('(prefers-color-scheme: dark)').matches && chrome;
    this.live = false;
    flushSync(() => this.root.render(
      <DocxEditor ref={this.ref} documentBuffer={bytes.slice().buffer} mode="editing" i18n={zhTW} colorMode={dark ? 'dark' : 'light'}
        author="PolyRead 使用者" fontFamilies={FONTS} showFileOpen={false} showHelpMenu={false} showZoomControl={false} showToolbar={chrome} showOutlineButton={chrome}
        showRuler={chrome} rulerUnit="cm" documentNameEditable={false} renderLogo={() => <span />} style={{ height: '100%' }}
        onError={(e) => { failed ??= e; if (this.live) console.error(e); }}
        onSelectionChange={() => this.ctx?.refresh()}
        onChange={() => { if (this.live) this.ctx?.changed(); }} />));
    for (let i = 0; i < 200 && !failed; i++) {
      if (this.pm?.getState() && this.pm.getLayout()) break;
      await settle(50);
    }
    if (failed) throw new Error(`檔案已損壞，或不是有效的 Word 文件`);
    if (!this.pm?.getState()) throw new Error('Word 文件載入逾時');
    await settle(250); // the editor normalises the document once right after the first layout
    this.live = true;
  }
  get pm() { return this.ref.current?.getEditorRef?.(); }
  async save() {
    const buf = await this.ref.current.save();
    if (!buf) throw new Error('無法產生 Word 檔案');
    return new Uint8Array(buf);
  }
  history(name) { const s = this.pm?.getState(); const p = s?.plugins.find((q) => q.key.startsWith('history$')); return p?.getState(s)?.[name]?.eventCount > 0; }
  canUndo() { return this.history('done'); }
  canRedo() { return this.history('undone'); }
  undo() { this.pm?.undo(); }
  redo() { this.pm?.redo(); }
  getZoom() { return this.ref.current?.getZoom?.() || 1; }
  setZoom(z) { this.ref.current?.setZoom(z); setTimeout(() => this.ctx.refresh(), 50); }
  status() { const r = this.ref.current; return r ? `第 ${r.getCurrentPage()} 頁，共 ${r.getTotalPages()} 頁` : ''; }
  find() { this.pm?.focus(); document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key: 'f', code: 'KeyF', ctrlKey: true, bubbles: true, cancelable: true })); }
  activate() { this.pm?.relayout(); }
  destroy() { const r = this.root; setTimeout(() => r.unmount()); }

  /** Standalone HTML of every laid-out page, for producing a PDF without Office. */
  printable() {
    const pages = this.host.querySelector('.paged-editor__pages');
    renderAllPagesNow(pages);
    const first = pages.querySelector('.layout-page'), w = first.offsetWidth, hh = first.offsetHeight;
    let css = '';
    // The editor also links web fonts; those sheets are blocked here and cannot be read.
    const readable = [...document.styleSheets].filter((s) => { try { return s.cssRules; } catch { return false; } });
    for (const s of readable) for (const r of s.cssRules) if (!(r instanceof CSSMediaRule && r.conditionText.includes('print'))) css += r.cssText;
    const body = [...pages.querySelectorAll('.layout-page')].map((p) => { const c = p.cloneNode(true); Object.assign(c.style, { margin: 0, boxShadow: 'none', border: 0, transform: 'none' }); return c.outerHTML; }).join('');
    return { w, h: hh, html: `<!doctype html><meta charset="utf-8"><style>${css}
      html,body{margin:0;height:auto;overflow:visible;background:#fff;color:#000;color-scheme:light}.layout-page{break-after:page;break-inside:avoid;overflow:hidden}.layout-page:last-child{break-after:auto}</style><body><div class="ep-root paged-editor__pages">${body}</div></body>` };
  }
}

export async function docxToPdf(bytes) {
  const ed = new WordEditor(null);
  Object.assign(ed.el.style, { position: 'fixed', left: '-5000px', top: 0, width: '1300px', height: '900px', display: 'flex' });
  document.body.append(ed.el);
  try {
    await ed.load(bytes, { chrome: false });
    await document.fonts.ready; await settle(300);
    // Blob images only resolve inside this window, so inline them for the print window.
    const { html, w, h: hh } = ed.printable();
    let out = html;
    for (const u of new Set(html.match(/blob:[^"')&\s]+/g) || [])) {
      const b = await (await fetch(u)).blob();
      out = out.replaceAll(u, await new Promise((r) => { const f = new FileReader(); f.onload = () => r(f.result); f.readAsDataURL(b); }));
    }
    return await window.native.htmlToPdf(out, w, hh);
  } finally { ed.destroy(); ed.el.remove(); }
}
