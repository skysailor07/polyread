import * as pdfjs from 'pdfjs-dist';

globalThis.pdfjsLib = pdfjs;
pdfjs.GlobalWorkerOptions.workerSrc = new URL('pdf.worker.js', location.href).href;
const base = new URL('pdfjs/', location.href).href;

export { pdfjs };
export function openPdf(bytes, opts = {}) {
  // pdf.js takes ownership of the buffer, so always hand it a copy.
  return pdfjs.getDocument({ data: bytes.slice(), cMapUrl: `${base}cmaps/`, standardFontDataUrl: `${base}standard_fonts/`, wasmUrl: `${base}wasm/`, iccUrl: `${base}iccs/`, ...opts });
}
export async function renderPage(page, scale, max = 5000) {
  let vp = page.getViewport({ scale });
  const k = Math.max(vp.width, vp.height) / max;
  if (k > 1) vp = page.getViewport({ scale: scale / k });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(vp.width)); canvas.height = Math.max(1, Math.round(vp.height));
  await page.render({ canvas, viewport: vp, background: '#fff' }).promise;
  return canvas;
}

/** Groups the text runs pdf.js reports into visual lines, in viewport units at scale 1 (top-left origin). */
export async function textLines(page) {
  const vp = page.getViewport({ scale: 1 });
  const tc = await page.getTextContent();
  const lines = [];
  for (const it of tc.items) {
    if (it.str === undefined || !it.str) continue;
    const m = pdfjs.Util.transform(vp.transform, it.transform);
    const size = Math.hypot(m[2], m[3]);
    if (Math.abs(m[1]) > 0.01 * size || !size) continue; // rotated text is left alone
    const run = { str: it.str, x: m[4], base: m[5], w: it.width, size, font: it.fontName, style: tc.styles[it.fontName] };
    if (!run.str.trim() && run.w === 0) continue;
    const l = lines.findLast((q) => Math.abs(q.base - run.base) < size * 0.25 && Math.abs(q.size - size) < size * 0.35 && run.x >= q.x + q.w - size * 0.5 && run.x - (q.x + q.w) < size * 1.1);
    if (l) {
      if (run.x - (l.x + l.w) > size * 0.18 && !/\s$/.test(l.str) && !/^\s/.test(run.str)) { l.str += ' '; run.gap = true; }
      l.str += run.str; l.w = Math.max(l.w, run.x + run.w - l.x); l.runs.push(run);
    } else if (run.str.trim()) lines.push({ ...run, runs: [run] });
  }
  return lines.map((l) => ({ ...l, str: l.str.trimEnd(), y: l.base - l.size * 0.88, h: l.size * 1.16 }));
}
