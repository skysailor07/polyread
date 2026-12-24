import { PDFDocument, PDFName, pushGraphicsState, popGraphicsState, concatTransformationMatrix, moveTo, lineTo, stroke, setLineWidth, setLineCap, setLineJoin, setStrokingRgbColor, rgb, BlendMode, degrees } from '@cantoo/pdf-lib';
import fontkit from '@cantoo/fontkit';

export { PDFDocument, degrees };

/** Reorders the pages of doc. Builds one flat page tree, because removing and re-adding pages breaks nested trees. */
export function orderPages(doc, next) {
  const pages = doc.getPages(), root = doc.catalog.Pages(), rootRef = doc.catalog.get(PDFName.of('Pages'));
  // Values inherited from inner tree nodes must move onto the page itself before those nodes go away.
  for (const { node } of pages) for (const k of ['Resources', 'MediaBox', 'CropBox', 'Rotate']) { const v = node.getInheritableAttribute(PDFName.of(k)); if (v) node.set(PDFName.of(k), v); }
  for (const p of pages) p.node.set(PDFName.of('Parent'), rootRef);
  root.set(PDFName.of('Kids'), doc.context.obj(next.map((i) => pages[i].ref)));
  root.set(PDFName.of('Count'), doc.context.obj(next.length));
}

const hex = (c) => [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16) / 255);

/** Pulls the first face out of a TrueType collection, because pdf-lib can only embed single fonts. */
export function ttfFromCollection(bytes, index = 0) {
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (v.getUint32(0) !== 0x74746366) return bytes;
  const at = v.getUint32(12 + index * 4);
  const n = v.getUint16(at + 4), head = 12 + n * 16;
  const recs = [];
  for (let i = 0; i < n; i++) { const p = at + 12 + i * 16; recs.push({ p, off: v.getUint32(p + 8), len: v.getUint32(p + 12) }); }
  let size = head;
  for (const r of recs) { r.to = size; size += (r.len + 3) & ~3; }
  const out = new Uint8Array(size), o = new DataView(out.buffer);
  out.set(bytes.subarray(at, at + 12));
  recs.forEach((r, i) => {
    out.set(bytes.subarray(r.p, r.p + 16), 12 + i * 16);
    o.setUint32(12 + i * 16 + 8, r.to);
    out.set(bytes.subarray(r.off, r.off + r.len), r.to);
  });
  return out;
}
const fonts = {};
export const systemFont = (bold) => (fonts[bold ? 1 : 0] ??= window.native.readFont(!!bold).then((f) => ttfFromCollection(f.bytes)));

/** Draws overlay objects permanently into the PDF. `views` gives each page's visible box and rotation. */
export async function flatten(bytes, objs, views) {
  const doc = await PDFDocument.load(bytes, { updateMetadata: false });
  doc.registerFontkit(fontkit);
  const embedded = {}, images = new Map();
  const font = async (bold) => (embedded[bold ? 1 : 0] ??= await doc.embedFont(await systemFont(bold), { subset: true }));
  const pages = doc.getPages();
  for (let i = 0; i < pages.length; i++) {
    const mine = objs.filter((o) => o.page === i);
    if (!mine.length) continue;
    const page = pages[i], { view: [x0, y0, x1, y1], rotate, unit = 1 } = views[i];
    const w = x1 - x0, h = y1 - y0, u = 1 / unit;
    // Map "as displayed" coordinates (origin bottom-left, y up) onto the page's own, possibly rotated, space.
    const m = { 0: [1, 0, 0, 1, x0, y0], 90: [0, 1, -1, 0, x0 + w, y0], 180: [-1, 0, 0, -1, x0 + w, y0 + h], 270: [0, -1, 1, 0, x0, y0 + h] }[rotate];
    const H = (rotate % 180 ? w : h) * unit;
    page.pushOperators(pushGraphicsState(), concatTransformationMatrix(m[0] * u, m[1] * u, m[2] * u, m[3] * u, m[4], m[5]));
    for (const o of mine) {
      if (o.type === 'hl') {
        for (const r of o.rects) page.drawRectangle({ x: o.x + r.x, y: H - o.y - r.y - r.h, width: r.w, height: r.h, color: rgb(...hex(o.color)), blendMode: BlendMode.Multiply });
      } else if (o.type === 'ink') {
        for (const s of o.strokes) {
          if (!s.length) continue;
          const P = (q) => [o.x + q[0], H - o.y - q[1]];
          page.pushOperators(pushGraphicsState(), setStrokingRgbColor(...hex(o.color)), setLineWidth(o.width), setLineCap(1), setLineJoin(1), moveTo(...P(s[0])),
            ...(s.length > 1 ? s.slice(1) : [[s[0][0] + 0.01, s[0][1]]]).map((q) => lineTo(...P(q))), stroke(), popGraphicsState());
        }
      } else if (o.type === 'rect') {
        page.drawRectangle({ x: o.x, y: H - o.y - o.h, width: o.w, height: o.h, borderColor: rgb(...hex(o.color)), borderWidth: o.width, ...(o.fill ? { color: rgb(...hex(o.fill)) } : {}) });
      } else if (o.type === 'image') {
        if (!images.has(o.src)) images.set(o.src, o.src.type === 'image/png' ? await doc.embedPng(o.src.bytes) : await doc.embedJpg(o.src.bytes));
        page.drawImage(images.get(o.src), { x: o.x, y: H - o.y - o.h, width: o.w, height: o.h });
      } else if (o.type === 'text') {
        if (o.cover) page.drawRectangle({ x: o.cover.x, y: H - o.cover.y - o.cover.h, width: o.cover.w, height: o.cover.h, color: rgb(...hex(o.cover.color)) });
        if (!o.text.trim()) continue;
        const f = await font(o.bold), face = f.embedder.font, em = face.unitsPerEm;
        const asc = face.ascent / em, desc = -face.descent / em, lh = 1.25;
        o.text.split('\n').forEach((line, k) => {
          if (!line) return;
          const base = o.y + o.size * (k * lh + (lh - asc - desc) / 2 + asc);
          page.drawText(line.replaceAll('\t', '    '), { x: o.x, y: H - base, size: o.size, font: f, color: rgb(...hex(o.color)) });
        });
      }
    }
    page.pushOperators(popGraphicsState());
  }
  return doc.save({ useObjectStreams: true });
}
