import JSZip from 'jszip';

export { JSZip };
const parser = new DOMParser();
export function parseXml(text) {
  const d = parser.parseFromString(text.replace(/^\uFEFF/, ''), 'application/xml');
  if (d.querySelector('parsererror')) throw new Error('檔案內容已損壞');
  return d;
}
export function serialize(doc) {
  const s = new XMLSerializer().serializeToString(doc);
  return s.startsWith('<?xml') ? s : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${s}`;
}
export const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
export const kids = (el, name) => (el ? [...el.children].filter((c) => !name || c.localName === name) : []);
export const kid = (el, name) => { if (el) for (const c of el.children) if (c.localName === name) return c; return null; };
/** kid(kid(a,'b'),'c') as path(a,'b','c') */
export const path = (el, ...names) => names.reduce((e, n) => kid(e, n), el);
export const deep = (el, name) => (el ? [...el.getElementsByTagNameNS('*', name)] : []);

export const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** An Office package that keeps every part it does not understand byte-for-byte. */
export class Package {
  static async open(bytes) {
    const p = new Package();
    try { p.zip = await JSZip.loadAsync(bytes); }
    catch {
      const ole = bytes[0] === 0xd0 && bytes[1] === 0xcf;
      throw new Error(ole ? '這個檔案有密碼保護，請先用 Office 移除密碼' : '檔案已損壞，或不是有效的 Office 檔案');
    }
    p.docs = new Map(); p.dirty = new Set(); p.urls = new Map();
    return p;
  }
  has(name) { return !!this.zip.file(name); }
  async xml(name) {
    if (this.docs.has(name)) return this.docs.get(name);
    const f = this.zip.file(name);
    if (!f) return null;
    const d = parseXml(await f.async('string'));
    this.docs.set(name, d);
    return d;
  }
  setXml(name, doc) { this.docs.set(name, doc); this.dirty.add(name); if (!this.zip.file(name)) this.zip.file(name, ''); }
  touch(name) { this.dirty.add(name); }
  async bytes(name) { return this.zip.file(name)?.async('uint8array'); }
  put(name, bytes) { this.zip.file(name, bytes); }
  remove(name) { this.zip.remove(name); this.docs.delete(name); this.dirty.delete(name); }
  static relsName(part) { const i = part.lastIndexOf('/'); return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`; }
  static resolve(part, target) {
    if (target.startsWith('/')) return target.slice(1);
    const seg = part.split('/').slice(0, -1);
    for (const s of target.split('/')) s === '..' ? seg.pop() : s !== '.' && seg.push(s);
    return seg.join('/');
  }
  /** Map of rId -> {type, target, external} for a part. */
  async rels(part) {
    const d = await this.xml(Package.relsName(part)), out = new Map();
    if (d) for (const r of kids(d.documentElement)) {
      const ext = r.getAttribute('TargetMode') === 'External', t = r.getAttribute('Target');
      out.set(r.getAttribute('Id'), { type: r.getAttribute('Type').split('/').pop(), target: ext ? t : Package.resolve(part, t), external: ext });
    }
    return out;
  }
  async addRel(part, type, target) {
    const name = Package.relsName(part);
    let d = await this.xml(name);
    if (!d) d = parseXml(`<Relationships xmlns="${PKG_REL}"/>`);
    const ids = new Set(kids(d.documentElement).map((r) => r.getAttribute('Id')));
    let n = 1; while (ids.has(`rId${n}`)) n++;
    const r = d.createElementNS(PKG_REL, 'Relationship');
    r.setAttribute('Id', `rId${n}`); r.setAttribute('Type', type.includes('/') ? type : `${REL}/${type}`); r.setAttribute('Target', target.startsWith('/') ? target : `/${target}`);
    d.documentElement.append(r);
    this.setXml(name, d);
    return `rId${n}`;
  }
  async contentType(part, type) {
    const d = await this.xml('[Content_Types].xml'), root = d.documentElement;
    if (part.startsWith('.')) {
      const e = part.slice(1);
      if (kids(root, 'Default').some((x) => x.getAttribute('Extension').toLowerCase() === e)) return;
      const x = d.createElementNS(root.namespaceURI, 'Default'); x.setAttribute('Extension', e); x.setAttribute('ContentType', type); root.prepend(x);
    } else {
      kids(root, 'Override').filter((x) => x.getAttribute('PartName') === `/${part}`).forEach((x) => x.remove());
      if (type) { const x = d.createElementNS(root.namespaceURI, 'Override'); x.setAttribute('PartName', `/${part}`); x.setAttribute('ContentType', type); root.append(x); }
    }
    this.touch('[Content_Types].xml');
  }
  freeName(prefix, ext) { let n = 1; while (this.has(`${prefix}${n}.${ext}`)) n++; return `${prefix}${n}.${ext}`; }
  async addImage(part, dir, img) {
    const ext = img.type === 'image/png' ? 'png' : 'jpeg';
    const name = this.freeName(`${dir}/image`, ext);
    this.put(name, img.bytes); await this.contentType(`.${ext}`, img.type);
    return this.addRel(part, 'image', name);
  }
  /** Object URL for an image part, or null for formats Chromium cannot draw (EMF/WMF/TIFF). */
  async imageUrl(name) {
    if (this.urls.has(name)) return this.urls.get(name);
    const type = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' }[name.split('.').pop().toLowerCase()];
    const b = type && (await this.bytes(name));
    const url = b ? URL.createObjectURL(new Blob([b], { type })) : null;
    this.urls.set(name, url);
    return url;
  }
  async save(mime) {
    for (const n of this.dirty) this.zip.file(n, serialize(this.docs.get(n)));
    this.dirty.clear();
    return this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: mime });
  }
  dispose() { for (const u of this.urls.values()) if (u) URL.revokeObjectURL(u); }
}
