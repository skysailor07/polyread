import { JSZip, esc } from '../zip.js';
import { pdfjs, openPdf, renderPage, textLines } from './lib.js';
import { docxParts } from '../blank.js';

const { OPS, Util } = pdfjs;
const tw = (pt) => Math.round(pt * 20), emu = (pt) => Math.round(pt * 12700);
const near = (a, b, t = 2) => Math.abs(a - b) <= t;
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

/** Built-in PDF -> Word: rebuilds paragraphs, ruled tables and pictures; pages without text become one picture. */
export async function pdfToDocx(bytes, onProgress) {
  const task = openPdf(bytes);
  task.onPassword = () => { task.destroy(); };
  let pdf; try { pdf = await task.promise; } catch { throw new Error('PDF 有密碼保護或已損壞'); }
  const zip = new JSZip(), rels = [], out = [];
  let img = 0;
  const picture = async (canvas, w, h) => {
    const blob = await new Promise((r) => canvas.toBlob(r, 'image/jpeg', 0.9)), id = ++img, cx = emu(w), cy = emu(h);
    zip.file(`word/media/image${id}.jpg`, await blob.arrayBuffer());
    rels.push(`<Relationship Id="rImg${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image${id}.jpg"/>`);
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Picture ${id}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}"><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  };
  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      onProgress?.(n, pdf.numPages);
      const page = await pdf.getPage(n), vp = page.getViewport({ scale: 1 });
      let lines = await textLines(page);
      const { images, segs } = await graphics(page, vp);
      const canvas = await renderPage(page, 2.5, 4000), px = pixels(canvas, vp.width), body = [];
      let left = 0, right = 0, top = 3, bottom = 0;
      if (!lines.length) {
        // Slightly under page size so the picture and its paragraph stay on one page.
        body.push(`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>${await picture(canvas, vp.width * 0.97, vp.height * 0.97)}</w:p>`);
      } else {
        // A page-sized picture is a background or a scan with its own text layer: the text is what matters then.
        const pics = images.filter((i) => i.w * i.h < vp.width * vp.height * 0.8);
        lines = lines.filter((l) => !pics.some((i) => l.x + l.w / 2 > i.x && l.x + l.w / 2 < i.x + i.w && l.base > i.y && l.base < i.y + i.h));
        const tables = findTables(segs), blocks = [...pics.map((i) => ({ y: i.y, y2: i.y + i.h, x: i.x, x2: i.x + i.w, pic: i }))];
        for (const t of tables) {
          lines = lines.flatMap((l) => takeCells(l, t));
          if (t.cells.some((c) => c.lines.length)) blocks.push({ y: t.ys[0], y2: t.ys.at(-1), x: t.xs[0], x2: t.xs.at(-1), table: t });
        }
        blocks.sort((a, b) => a.y - b.y);
        lines.sort((a, b) => a.base - b.base || a.x - b.x);
        const maxRight = Math.max(0, ...lines.map((l) => l.x + l.w)), flow = [];
        let i = 0;
        for (const b of [...blocks, null]) {
          const part = []; while (i < lines.length && (!b || lines[i].base < b.y + 2)) part.push(lines[i++]);
          flow.push(...paragraphs(part, vp.width, maxRight));
          if (b) flow.push(b);
        }
        const x1 = Math.min(...flow.map((p) => p.x)), x2 = Math.max(...flow.map((p) => p.x2));
        left = Math.max(18, Math.min(90, x1)); right = Math.max(18, Math.min(90, vp.width - x2));
        top = Math.max(18, Math.min(90, flow[0].y)); bottom = 25;
        let prev = null;
        for (const p of flow) {
          const before = prev ? Math.max(0, p.y - prev.y2) : Math.max(0, p.y - top);
          if (p.pic) {
            const { x, y, w, h } = p.pic, k = canvas.width / vp.width, c = document.createElement('canvas');
            c.width = Math.max(1, Math.round(w * k)); c.height = Math.max(1, Math.round(h * k));
            c.getContext('2d').drawImage(canvas, -Math.round(x * k), -Math.round(y * k));
            body.push(`<w:p><w:pPr><w:spacing w:before="${tw(Math.min(before, 200))}" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="${tw(Math.max(0, x - left))}"/></w:pPr>${await picture(c, w, h)}</w:p>`);
          } else if (p.table) body.push(gapXml(prev?.table ? Math.max(1, before) : before), tableXml(p.table, left, page, px));
          else body.push(paraXml(p, Math.min(before, 200), left, page, px));
          prev = p;
        }
      }
      const W = tw(vp.width), H = tw(vp.height);
      const sect = `<w:sectPr><w:pgSz w:w="${W}" w:h="${H}"${W > H ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${tw(top)}" w:right="${tw(right)}" w:bottom="${tw(bottom)}" w:left="${tw(left)}" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
      out.push(...body, n === pdf.numPages ? `${/<\/w:tbl>$/.test(body.at(-1) || '') ? gapXml(1) : ''}${sect}` : `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>${sect}</w:pPr></w:p>`);
      page.cleanup();
    }
  } finally { task.destroy(); }
  docxParts(zip, out.join(''), rels.join(''));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** Finds pictures and horizontal/vertical rules on a page, in viewport units at scale 1. */
async function graphics(page, vp) {
  const { fnArray, argsArray } = await page.getOperatorList();
  const images = [], segs = [], stack = []; let m = vp.transform;
  const box = (t, [x0, y0, x1, y1]) => { const X = [], Y = []; for (const [x, y] of [[x0, y0], [x1, y0], [x0, y1], [x1, y1]]) { X.push(t[0] * x + t[2] * y + t[4]); Y.push(t[1] * x + t[3] * y + t[5]); } return { x: Math.min(...X), y: Math.min(...Y), x2: Math.max(...X), y2: Math.max(...Y) }; };
  const seg = (a) => {
    const w = a.x2 - a.x, h = a.y2 - a.y;
    if (h <= 2.5 && w > 5) segs.push({ v: false, at: (a.y + a.y2) / 2, a: a.x, b: a.x2 });
    else if (w <= 2.5 && h > 5) segs.push({ v: true, at: (a.x + a.x2) / 2, a: a.y, b: a.y2 });
  };
  const image = (t) => {
    const b = box(t, [0, 0, 1, 1]), x = Math.max(0, b.x), y = Math.max(0, b.y), x2 = Math.min(vp.width, b.x2), y2 = Math.min(vp.height, b.y2);
    if (x2 - x < 6 || y2 - y < 6) return;
    // Some producers cut one picture into strips; join the ones that touch.
    let r = { x, y, x2, y2 };
    for (let k = images.length - 1; k >= 0; k--) { const o = images[k]; if (r.x <= o.x2 + 0.5 && o.x <= r.x2 + 0.5 && r.y <= o.y2 + 0.5 && o.y <= r.y2 + 0.5) { r = { x: Math.min(r.x, o.x), y: Math.min(r.y, o.y), x2: Math.max(r.x2, o.x2), y2: Math.max(r.y2, o.y2) }; images.splice(k, 1); } }
    images.push(r);
  };
  fnArray.forEach((fn, i) => {
    const a = argsArray[i];
    if (fn === OPS.save) stack.push(m);
    else if (fn === OPS.restore) m = stack.pop() ?? m;
    else if (fn === OPS.transform) m = Util.transform(m, a);
    else if (fn === OPS.paintFormXObjectBegin) { stack.push(m); if (a?.[0]) m = Util.transform(m, a[0]); }
    else if (fn === OPS.paintFormXObjectEnd) m = stack.pop() ?? m;
    else if (fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject || fn === OPS.paintImageMaskXObject) image(m);
    else if (fn === OPS.constructPath && a[0] !== OPS.endPath) {
      const d = a[1]?.[0]; if (!d?.length) return;
      const strokes = [OPS.stroke, OPS.closeStroke, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke].includes(a[0]);
      let pts = [], curved = false;
      const flush = () => {
        if (!curved && pts.length > 1) {
          const X = pts.map((p) => p[0]), Y = pts.map((p) => p[1]);
          if (strokes) for (let k = 1; k < pts.length; k++) seg(box(m, [Math.min(pts[k - 1][0], pts[k][0]), Math.min(pts[k - 1][1], pts[k][1]), Math.max(pts[k - 1][0], pts[k][0]), Math.max(pts[k - 1][1], pts[k][1])]));
          else if (pts.length >= 4) seg(box(m, [Math.min(...X), Math.min(...Y), Math.max(...X), Math.max(...Y)]));
        }
        pts = []; curved = false;
      };
      for (let k = 0; k < d.length;) {
        const op = d[k++];
        if (op === 0) { flush(); pts.push([d[k++], d[k++]]); } else if (op === 1) pts.push([d[k++], d[k++]]);
        else if (op === 2) { curved = true; k += 6; } else if (op === 3) { curved = true; k += 4; } else if (pts.length) pts.push(pts[0]);
      }
      flush();
    }
  });
  return { images: images.map((r) => ({ x: r.x, y: r.y, w: r.x2 - r.x, h: r.y2 - r.y })), segs };
}

/** Groups rules that touch each other into grids. */
function findTables(segs) {
  const groups = [];
  const touch = (p, q) => (p.v === q.v ? near(p.at, q.at) && p.a <= q.b + 3 && q.a <= p.b + 3 : p.at >= q.a - 3 && p.at <= q.b + 3 && q.at >= p.a - 3 && q.at <= p.b + 3);
  if (segs.length > 6000) return [];
  for (const s of segs) { const hit = groups.filter((g) => g.some((q) => touch(s, q))); if (!hit.length) groups.push([s]); else { hit[0].push(s); for (const g of hit.slice(1)) { hit[0].push(...g); groups.splice(groups.indexOf(g), 1); } } }
  const uniq = (list) => list.sort((a, b) => a - b).reduce((r, v) => (r.length && v - r.at(-1) < 4 ? r : [...r, v]), []);
  return groups.flatMap((g) => {
    const V = g.filter((s) => s.v), Hs = g.filter((s) => !s.v), xs = uniq(V.map((s) => s.at)), ys = uniq(Hs.map((s) => s.at));
    if (xs.length < 2 || ys.length < 2 || (xs.length - 1) * (ys.length - 1) < 2 || xs.length > 60) return [];
    const ruled = (list, at, mid) => list.some((s) => near(s.at, at, 4) && s.a <= mid && s.b >= mid);
    const R = ys.length - 1, C = xs.length - 1, own = Array.from({ length: R }, () => Array(C).fill(null)), cells = [];
    for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) {
      if (own[r][c]) continue;
      let cs = 1, rs = 1; const my = (ys[r] + ys[r + 1]) / 2, mx = (xs[c] + xs[c + 1]) / 2;
      while (c + cs < C && !own[r][c + cs] && !ruled(V, xs[c + cs], my)) cs++;
      while (r + rs < R && !ruled(Hs, ys[r + rs], mx)) rs++;
      const cell = { r, c, cs, rs, lines: [] }; cells.push(cell);
      for (let y = r; y < r + rs; y++) for (let x = c; x < c + cs; x++) own[y][x] = cell;
    }
    return [{ xs, ys, cells, own }];
  });
}
/** Moves the parts of a line that sit inside the table into its cells; returns what is left outside. */
function takeCells(l, t) {
  const y = l.base - l.size * 0.3;
  if (y < t.ys[0] || y > t.ys.at(-1)) return [l];
  const rest = [], r = t.ys.findLastIndex((v) => v <= y);
  for (const run of l.runs) {
    const x = run.x + run.w / 2, c = t.xs.findLastIndex((v) => v <= x);
    const cell = c >= 0 && x < t.xs.at(-1) ? t.own[Math.min(r, t.own.length - 1)][Math.min(c, t.xs.length - 2)] : null;
    const list = cell ? cell.lines : rest, last = list.at(-1);
    if (last && last.src === l) { last.runs.push(run); last.str += (run.gap ? ' ' : '') + run.str; last.w = run.x + run.w - last.x; }
    else if (run.str.trim()) list.push({ ...l, src: l, runs: [{ ...run, gap: false }], str: run.str, x: run.x, w: run.w });
  }
  return rest;
}

/** Reads text and background colours from the rendered page. */
function pixels(canvas, width) {
  const g = canvas.getContext('2d'), k = canvas.width / width;
  const hex = (c) => [c >> 16, (c >> 8) & 255, c & 255].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
  return (x, y, w, h) => {
    const X = Math.max(0, Math.round(x * k)), Y = Math.max(0, Math.round(y * k)), W = Math.min(canvas.width - X, Math.round(w * k)), H = Math.min(canvas.height - Y, Math.round(h * k));
    if (W < 1 || H < 1) return { bg: 'FFFFFF', fg: '000000' };
    const { data: d } = g.getImageData(X, Y, W, H), count = new Map();
    for (let i = 0; i < d.length; i += 4) { const c = (d[i] << 16) | (d[i + 1] << 8) | d[i + 2]; count.set(c, (count.get(c) || 0) + 1); }
    const bg = [...count].reduce((a, b) => (b[1] > a[1] ? b : a))[0];
    let fg = bg, best = 0; const dist = (c) => Math.abs((c >> 16) - (bg >> 16)) + Math.abs(((c >> 8) & 255) - ((bg >> 8) & 255)) + Math.abs((c & 255) - (bg & 255));
    for (const [c, n] of count) { const v = dist(c); if (v > best && (n > 1 || v > best + 60)) { best = v; fg = c; } }
    return { bg: hex(bg), fg: best < 40 ? '000000' : hex(fg) };
  };
}
const isWhite = (c) => parseInt(c.slice(0, 2), 16) + parseInt(c.slice(2, 4), 16) + parseInt(c.slice(4), 16) > 738;

function paragraphs(lines, width, maxRight) {
  const paras = [];
  for (const l of lines) {
    const p = paras.at(-1), last = p?.lines.at(-1);
    if (last && Math.abs(last.base - l.base) < l.size * 0.4) { p.lines.push({ ...l, tab: true }); p.x2 = Math.max(p.x2, l.x + l.w); p.y2 = Math.max(p.y2, l.base + l.size * 0.3); continue; }
    const gap = last ? l.base - last.base : 0;
    const flows = last && !last.tab && Math.abs(last.size - l.size) < 0.6 && gap < l.size * 1.9 && last.x + last.w > maxRight - l.size * 3 && Math.abs(l.x - p.x) < l.size * 2.6 && !/^([•‧●■◆⚫\-–]|\(?\d+[.)、])\s*/.test(l.str);
    if (flows) { p.lines.push(l); p.x = Math.min(p.x, l.x); p.x2 = Math.max(p.x2, l.x + l.w); p.y2 = l.base + l.size * 0.3; }
    else paras.push({ lines: [l], x: l.x, x2: l.x + l.w, y: l.base - l.size, y2: l.base + l.size * 0.3 });
  }
  for (const p of paras) { const mid = (p.x + p.x2) / 2; p.center = p.lines.length === 1 && Math.abs(mid - width / 2) < 6 && p.x > width * 0.2; }
  return paras;
}
const cjk = /[\u2e80-\u9fff\uff00-\uffef]/;
function runsXml(lines, page, px, inCell) {
  return lines.map((l, i) => {
    const prev = lines[i - 1], { bg, fg } = px(l.x, l.y, l.w, l.h);
    const glue = prev && !l.tab && !(cjk.test(prev.str.at(-1)) || cjk.test(l.str[0])) ? ' ' : '';
    const shade = !inCell && !isWhite(bg) ? `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>` : '';
    const parts = [];
    for (const r of l.runs) {
      let name = ''; try { name = page.commonObjs.get(r.font)?.name || ''; } catch { /* font data not loaded */ }
      const style = (/bold|black|heavy/i.test(name) ? '<w:b/>' : '') + (/italic|oblique/i.test(name) ? '<w:i/>' : ''), text = (r.gap ? ' ' : '') + r.str, last = parts.at(-1);
      if (last?.style === style) last.text += text; else parts.push({ style, text });
    }
    if (parts.length) { parts[0].text = glue + parts[0].text; parts.at(-1).text = parts.at(-1).text.trimEnd(); }
    // The black-circle emoji is how pdf.js reports Symbol bullets.
    return (l.tab ? '<w:r><w:tab/></w:r>' : '') + parts.filter((p) => p.text).map((p) => `<w:r><w:rPr>${p.style}<w:color w:val="${fg}"/><w:sz w:val="${Math.max(2, Math.round(l.size * 2))}"/>${shade}</w:rPr><w:t xml:space="preserve">${esc(p.text.replaceAll('⚫', '●'))}</w:t></w:r>`).join('');
  }).join('');
}
const gapXml = (pt) => (pt < 1 ? '' : `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${Math.min(4000, tw(pt))}" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>`);
function paraXml(p, before, left, page, px) {
  const tabs = p.lines.filter((l) => l.tab).map((l) => `<w:tab w:val="left" w:pos="${Math.max(1, tw(l.x - left))}"/>`).join('');
  return `<w:p><w:pPr>${tabs ? `<w:tabs>${tabs}</w:tabs>` : ''}<w:spacing w:before="${tw(before)}" w:after="0" w:line="240" w:lineRule="auto"/>${!p.center && p.x - left > 4 ? `<w:ind w:left="${tw(p.x - left)}"/>` : ''}${p.center ? '<w:jc w:val="center"/>' : ''}</w:pPr>${runsXml(p.lines, page, px)}</w:p>`;
}
function tableXml({ xs, ys, cells, own }, left, page, px) {
  const rows = own.map((row, r) => {
    let c = 0, tcs = '';
    while (c < row.length) {
      const cell = row[c], w = xs[cell.c + cell.cs] - xs[cell.c], { bg } = px(xs[cell.c] + 2, ys[cell.r] + 2, w - 4, ys[cell.r + cell.rs] - ys[cell.r] - 4), first = cell.r === r;
      const groups = []; if (first) for (const l of cell.lines) { const g = groups.at(-1); if (g && Math.abs(g[0].base - l.base) < l.size * 0.4) g.push({ ...l, tab: true }); else groups.push([l]); }
      const w0 = xs[cell.c], jc = (g) => { const a = g[0].x - w0, b = w0 + w - g.at(-1).x - g.at(-1).w; return a > 12 && near(a, b, 4) ? '<w:jc w:val="center"/>' : a > 24 && b < 12 ? '<w:jc w:val="right"/>' : ''; };
      tcs += `<w:tc><w:tcPr><w:tcW w:w="${tw(w)}" w:type="dxa"/>${cell.cs > 1 ? `<w:gridSpan w:val="${cell.cs}"/>` : ''}${cell.rs > 1 ? (first ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>') : ''}${isWhite(bg) ? '' : `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`}</w:tcPr>${groups.length ? groups.map((g) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>${jc(g)}</w:pPr>${runsXml(g, page, px, true)}</w:p>`).join('') : '<w:p/>'}</w:tc>`;
      c = cell.c + cell.cs;
    }
    return `<w:tr><w:trPr><w:trHeight w:val="${tw(ys[r + 1] - ys[r])}" w:hRule="atLeast"/></w:trPr>${tcs}</w:tr>`;
  }).join('');
  const line = (n) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="${tw(xs.at(-1) - xs[0])}" w:type="dxa"/><w:tblInd w:w="${tw(xs[0] - left)}" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(line).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${xs.slice(1).map((x, i) => `<w:gridCol w:w="${tw(x - xs[i])}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
}
