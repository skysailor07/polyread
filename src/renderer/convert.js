import { FileText, X, Plus } from 'lucide';
import { h, icon, modal, toast, errText } from './ui.js';
import { openPdf, renderPage } from './pdf/lib.js';

const { native } = window;
const extOf = (n) => n.split('.').pop().toLowerCase();
const TARGETS = {
  pdf: [['docx', 'Word 文件 (.docx)'], ['doc', 'Word 97-2003 (.doc)']],
  docx: [['pdf', 'PDF 文件 (.pdf)'], ['doc', 'Word 97-2003 (.doc)']],
  doc: [['pdf', 'PDF 文件 (.pdf)'], ['docx', 'Word 文件 (.docx)']],
  xlsx: [['pdf', 'PDF 文件 (.pdf)']], xls: [['pdf', 'PDF 文件 (.pdf)'], ['xlsx', 'Excel 活頁簿 (.xlsx)']],
  pptx: [['pdf', 'PDF 文件 (.pdf)']], ppt: [['pdf', 'PDF 文件 (.pdf)'], ['pptx', 'PowerPoint 簡報 (.pptx)']],
};

/**
 * Returns {bytes, simple}: Office does the work when installed, otherwise the built-in converter.
 * Word stops at a notice when it opens a PDF, so PDF to .docx uses Word only when the user picks it.
 */
export async function convert(bytes, from, to, onProgress, viaWord = false) {
  let officeError = null;
  const builtin = from === 'pdf' && to === 'docx' && !viaWord;
  if (!builtin && await native.hasOffice(from)) {
    try { return { bytes: await native.officeConvert(bytes, from, to), simple: false }; } catch (e) { officeError = e; console.warn('Office conversion failed', e); }
  }
  if (from === 'docx' && to === 'pdf') return { bytes: await (await import('./docx/editor.jsx')).docxToPdf(bytes), simple: true };
  if (from === 'pdf' && to === 'docx') return { bytes: await (await import('./pdf/toword.js')).pdfToDocx(bytes, onProgress), simple: true };
  throw new Error(officeError ? `Office 無法轉換這個檔案（${errText(officeError)}）` : '這種轉換需要電腦裝有 Microsoft Office');
}

export const toPdfBytes = async (ed, kind) => { const b = await ed.save(); return kind === 'pdf' ? b : (await convert(b, kind, 'pdf')).bytes; };

export async function printPdf(bytes) {
  const box = document.getElementById('print'), urls = [];
  const task = openPdf(bytes), pdf = await task.promise;
  try {
    for (let i = 1; i <= pdf.numPages; i++) {
      const c = await renderPage(await pdf.getPage(i), 200 / 72, 3200), blob = await new Promise((r) => c.toBlob(r, 'image/jpeg', 0.92));
      const img = h('img', { src: URL.createObjectURL(blob), alt: '' }); urls.push(img.src); box.append(img); await img.decode();
    }
    const reason = await native.print();
    if (reason && !/cancel/i.test(reason)) throw new Error(reason);
  } finally { box.replaceChildren(); urls.forEach((u) => URL.revokeObjectURL(u)); task.destroy(); }
}

export async function convertDialog({ current, openResult }) {
  const items = [];
  if (current) items.push({ name: current.name, ext: current.kind, tab: current });
  let running = false;
  const hasWord = await native.hasOffice('docx');
  await modal('轉檔', (close) => {
    const list = h('div.srcs'), target = h('select'), openAfter = h('input', { type: 'checkbox', checked: true }), viaWord = h('input', { type: 'checkbox' });
    const wordRow = h('label', { style: { display: 'none', gap: '8px', marginBottom: '8px' } }, viaWord, '用 Microsoft Word 轉換（Word 會跳出提示，請按「確定」）');
    const go = h('button.primary', { type: 'button', onclick: () => run() }, '開始轉檔'), cancel = h('button', { type: 'button', onclick: () => { if (!running) close(); } }, '關閉');
    const note = h('p.hint');
    const draw = () => {
      list.replaceChildren(...(items.length ? items.map((it) => h('div.src', icon(FileText, 16), h('span.nm', { title: it.path || it.name }, it.name), h('span', { className: `st ${it.cls || ''}` }, it.state || ''),
        running ? null : h('button.tabx', { type: 'button', 'aria-label': `移除 ${it.name}`, onclick: () => { items.splice(items.indexOf(it), 1); draw(); } }, icon(X, 13)))) : [h('p.hint', { style: { padding: '0 12px' } }, '還沒有選擇檔案')]));
      const common = items.length ? TARGETS[items[0].ext].filter(([t]) => items.every((it) => TARGETS[it.ext].some(([x]) => x === t))) : [];
      const old = target.value;
      target.replaceChildren(...common.map(([v, l]) => h('option', { value: v }, l)));
      if (common.some(([v]) => v === old)) target.value = old;
      target.disabled = running || !common.length; go.disabled = running || !common.length; cancel.disabled = running;
      hint();
    };
    const hint = () => {
      const fromPdf = items.some((i) => i.ext === 'pdf');
      wordRow.style.display = hasWord && fromPdf && target.value === 'docx' ? 'flex' : 'none';
      note.textContent = items.length && !target.options.length ? '這些檔案沒有共同的輸出格式，請分開轉換。'
        : fromPdf && target.value === 'doc' ? 'Word 會跳出一個提示視窗，請按「確定」繼續。' : fromPdf ? 'PDF 轉 Word 會重建段落、表格與圖片，複雜的排版和向量圖表可能和原稿有落差。掃描的 PDF 不會辨識文字。' : '';
    };
    const add = async () => {
      for (const p of await native.openDialog(Object.keys(TARGETS))) if (!items.some((i) => i.path === p)) items.push({ path: p, name: p.split(/[\\/]/).pop(), ext: extOf(p) });
      draw();
    };
    const run = async () => {
      const to = target.value, names = items.map((i) => i.name.replace(/\.[^.]+$/, `.${to}`));
      const paths = items.length === 1 ? [await native.saveDialog(items[0].path ? items[0].path.replace(/\.[^.]+$/, `.${to}`) : names[0], to)] : await native.folderDialog(names);
      if (!paths?.[0]) return;
      running = true; let ok = 0;
      for (const [k, it] of items.entries()) {
        const set = (state, cls = '') => { it.state = state; it.cls = cls; draw(); };
        set('轉換中…');
        try {
          const src = it.tab ? await it.tab.ed.save() : (await native.read(it.path)).bytes;
          const r = await convert(src, it.ext, to, (n, all) => set(`第 ${n}/${all} 頁`), viaWord.checked);
          await native.write(paths[k], r.bytes);
          set(r.simple ? '完成（簡易轉換）' : '完成', 'ok'); ok++;
        } catch (e) { console.error(e); set(errText(e), 'bad'); }
      }
      running = false; draw();
      if (ok === items.length) { close(); toast(ok > 1 ? `已轉換 ${ok} 個檔案` : '轉檔完成'); if (openAfter.checked && ok === 1 && to !== 'doc') openResult(paths[0]); }
    };
    target.onchange = hint;
    draw();
    return { body: [list, h('button.plain', { type: 'button', onclick: add }, icon(Plus, 16), '加入檔案'), h('label.field', { style: { marginTop: '16px' } }, '轉換成', target), wordRow, h('label', { style: { display: 'flex', gap: '8px' } }, openAfter, '完成後開啟檔案（單一檔案）'), note], actions: [cancel, go] };
  }, { wide: true });
}
