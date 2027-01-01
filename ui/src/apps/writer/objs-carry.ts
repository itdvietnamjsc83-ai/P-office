/* Đối tượng giữ nguyên XML gốc (ảnh đã cắt, EMF, biểu đồ, đối tượng nhúng…) chép từ tài liệu khác: XML trỏ tới phần trong gói của tài liệu nguồn
   (r:embed, r:id). Lúc dán chỉ ghi nhớ gói nguồn; lúc lưu mới chép các phần đó (và phần chúng trỏ tiếp) sang gói đích, đổi r:id cho khớp. */
import JSZip from 'jszip';
import { parseXml, readRels, relsPath, writeRels, type Rel } from './docx-common';

export interface CarrySink {
  has: (path: string) => boolean;
  put: (path: string, data: Uint8Array | string, type?: string) => void;
  rel: (type: string, target: string, external?: boolean) => string;
}
const REL_ATTR = /(\sr:(?:id|embed|link|pict|dm|lo|qs|cs)=")([^"]+)(")/g;
export const hasRels = (xml: string) => /\sr:(?:id|embed|link|pict|dm|lo|qs|cs)="/.test(xml);
const dir = (p: string) => p.slice(0, p.lastIndexOf('/') + 1);
const abs = (from: string, t: string) => { if (t[0] === '/') return t.slice(1); const o: string[] = []; for (const x of (dir(from) + t).split('/')) { if (x === '..') o.pop(); else if (x && x !== '.') o.push(x); } return o.join('/'); };

/** Trả về bảng đối tượng mới (r:id đã trỏ vào gói đích) nếu có đối tượng mang sang còn dùng trong bài; không thì undefined */
export async function carryObjs(objs: Record<string, string>, xsrc: Record<string, Uint8Array>, html: string, sink: CarrySink): Promise<Record<string, string> | undefined> {
  const keys = Object.keys(xsrc).filter((k) => objs[k] && html.includes(`data-kobj="${k}"`)); if (!keys.length) return undefined;
  const out = { ...objs }, zips = new Map<Uint8Array, { zip: JSZip; rels: Rel[]; type: (p: string) => string | undefined; done: Map<string, string>; ids: Map<string, string> }>();
  let n = 0;
  for (const k of keys) {
    let z = zips.get(xsrc[k]);
    if (!z) {
      const zip = await JSZip.loadAsync(xsrc[k]), txt = async (p: string) => zip.file(p)?.async('string');
      const ct = await txt('[Content_Types].xml'), over = new Map<string, string>(), def = new Map<string, string>();
      if (ct) { const d = parseXml(ct); for (const e of Array.from(d.getElementsByTagName('Override'))) over.set(e.getAttribute('PartName')!, e.getAttribute('ContentType')!); for (const e of Array.from(d.getElementsByTagName('Default'))) def.set(e.getAttribute('Extension')!.toLowerCase(), e.getAttribute('ContentType')!); }
      z = { zip, rels: readRels(await txt(relsPath('word/document.xml'))), type: (p) => over.get('/' + p) ?? def.get(p.slice(p.lastIndexOf('.') + 1).toLowerCase()), done: new Map(), ids: new Map() };
      zips.set(xsrc[k], z);
    }
    const s = z;
    const copy = async (p: string): Promise<string | undefined> => {
      const had = s.done.get(p); if (had) return had;
      const f = s.zip.file(p); if (!f) return undefined;
      const dot = p.lastIndexOf('.'), stem = p.slice(0, dot).replace(/_x\d+$|\d+$/, ''), ext = p.slice(dot); let to: string;
      do to = `${stem}_x${++n}${ext}`; while (sink.has(to));
      s.done.set(p, to); sink.put(to, await f.async('uint8array'), s.type(p));
      const rx = await s.zip.file(relsPath(p))?.async('string');
      if (rx) { const rs: Rel[] = []; for (const r of readRels(rx)) { if (r.mode === 'External') { rs.push(r); continue; } const t = await copy(abs(p, r.target)); if (t) rs.push({ ...r, target: '/' + t }); } sink.put(relsPath(to), writeRels(rs)); }
      return to;
    };
    const map = new Map<string, string>();
    for (const m of objs[k].matchAll(REL_ATTR)) {
      if (map.has(m[2])) continue;
      let id = s.ids.get(m[2]); const r = s.rels.find((x) => x.id === m[2]);
      if (!id && r) { if (r.mode === 'External') id = sink.rel(r.type, r.target, true); else { const t = await copy(abs('word/document.xml', r.target)); if (t) id = sink.rel(r.type, t.startsWith('word/') ? t.slice(5) : '/' + t); } if (id) s.ids.set(m[2], id); }
      if (id) map.set(m[2], id);
    }
    out[k] = objs[k].replace(REL_ATTR, (a, x: string, id: string, y: string) => (map.has(id) ? x + map.get(id) + y : a));
  }
  return out;
}
