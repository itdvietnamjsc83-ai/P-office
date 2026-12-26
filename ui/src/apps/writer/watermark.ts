/* Hình mờ và màu trang của Writer trong DOCX, như Word:
   – hình mờ chữ: WordArt (v:shape kiểu 136) trong đầu trang, mã PowerPlusWaterMarkObject; hình mờ ảnh: mã WordPictureWatermark;
   – màu trang: w:background ngay trong w:document và cờ w:displayBackgroundShape ở settings.xml.
   Hình mờ tách khỏi nội dung đầu trang lúc đọc và ghép lại vào mọi phần đầu trang đang dùng lúc lưu. */
import type JSZip from 'jszip';
import { bytesToB64, zipBytes } from '../../shell/blobs';
import { NS_DECL, relsPath } from './docx-common';
import type { Watermark } from './design';

export const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const V = 'urn:schemas-microsoft-com:vml';
const MARK = /PowerPlusWaterMarkObject|WordPictureWatermark/;
const VML_COLORS: Record<string, string> = { silver: '#C0C0C0', gray: '#808080', black: '#000000', white: '#FFFFFF', red: '#FF0000', maroon: '#800000', yellow: '#FFFF00', olive: '#808000', lime: '#00FF00', green: '#008000', aqua: '#00FFFF', teal: '#008080', blue: '#0000FF', navy: '#000080', fuchsia: '#FF00FF', purple: '#800080' };
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const r2 = (n: number) => Math.round(n * 100) / 100;
/** độ, 0–359, theo chiều kim đồng hồ */
export const normAngle = (a: number) => ((Math.round(a * 10) / 10) % 360 + 360) % 360;

/* ---------- bố trí ---------- */
/** Khung chữ (nét chữ, không tính khoảng trống quanh chữ) khi viết ở cỡ 100 px */
export function inkBox(text: string, font: string, bold = false): { w: number; asc: number; desc: number; left: number } {
  const g = typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d');
  if (!g || !g.measureText) return { w: text.length * 55, asc: 70, desc: 5, left: 0 };
  g.font = `${bold ? '700 ' : ''}100px "${font.replace(/"/g, '')}", serif`;
  const m = g.measureText(text);
  const left = m.actualBoundingBoxLeft ?? 0, right = m.actualBoundingBoxRight ?? m.width;
  return { w: Math.max(1, left + right), asc: Math.max(1, m.actualBoundingBoxAscent ?? 70), desc: m.actualBoundingBoxDescent ?? 0, left };
}
/** Cỡ hình mờ chữ (pt). size = cỡ chữ người dùng đặt; không đặt thì to nhất vừa vùng chữ của trang (tối đa 144 pt), như mục Tự động của Word */
export function textSize(w: Pick<Watermark, 'text' | 'font' | 'rot' | 'size'>, areaW: number, areaH: number): { w: number; h: number } {
  const k = inkBox(w.text || ' ', w.font), bw = k.w / 100, bh = (k.asc + k.desc) / 100;
  let s = w.size ?? 0;
  if (!s) {
    const a = (w.rot * Math.PI) / 180, c = Math.abs(Math.cos(a)), n = Math.abs(Math.sin(a));
    s = Math.min(144, areaW / (bw * c + bh * n), areaH / (bw * n + bh * c));
  }
  return { w: r2(Math.max(4, bw * s)), h: r2(Math.max(4, bh * s)) };
}

/* ---------- đọc ---------- */
const styleOf = (el: Element) => { const o: Record<string, string> = {}; for (const d of (el.getAttribute('style') ?? '').split(';')) { const i = d.indexOf(':'); if (i > 0) o[d.slice(0, i).trim().toLowerCase()] = d.slice(i + 1).trim(); } return o; };
const ptOf = (v?: string) => { const m = /^(-?[\d.]+)(pt|in|cm|mm|px)?$/.exec(v ?? ''); return m ? +m[1] * ({ pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, px: 0.75 }[m[2] ?? 'px'] ?? 1) : 0; };
const colorOf = (v: string | null) => { const s = (v ?? '').replace(/\[.*$/, '').trim().toLowerCase(); if (VML_COLORS[s]) return VML_COLORS[s]; const m = /^#([0-9a-f]{6}|[0-9a-f]{3})$/.exec(s); return m ? '#' + (m[1].length === 3 ? m[1].replace(/./g, '$&$&') : m[1]).toUpperCase() : '#C0C0C0'; };
const frac = (v: string | null, d: number) => (!v ? d : /f$/.test(v) ? parseFloat(v) / 65536 : /%$/.test(v) ? parseFloat(v) / 100 : parseFloat(v));
const shapesOf = (d: Document) => Array.from(d.getElementsByTagNameNS(V, 'shape')).filter((s) => MARK.test((s.getAttribute('id') ?? '') + (s.getAttribute('alt') ?? '')));
/** Hình mờ trong một phần đầu trang; img: r:id → ảnh (data URL) */
export function readWatermark(xml: string | undefined, img: (rid: string) => string | undefined = () => undefined): Watermark | null {
  if (!xml || !MARK.test(xml)) return null;
  const sh = shapesOf(new DOMParser().parseFromString(xml, 'application/xml'))[0]; if (!sh) return null;
  const st = styleOf(sh), rot = normAngle(parseFloat(st.rotation ?? '0') || 0), w = r2(ptOf(st.width)), h = r2(ptOf(st.height));
  const base = { rot, w, h, ...(st['mso-position-horizontal-relative'] === 'page' ? { page: true } : {}) };
  const id = sh.getElementsByTagNameNS(V, 'imagedata')[0];
  if (id) {
    const src = img(id.getAttributeNS(REL_NS, 'id') ?? id.getAttribute('r:id') ?? ''); if (!src) return null;
    return { ...base, text: '', font: 'Arial', color: '#C0C0C0', opacity: 1, img: src, wash: !!id.getAttribute('gain') };
  }
  const tp = sh.getElementsByTagNameNS(V, 'textpath')[0]; if (!tp) return null;
  const f = sh.getElementsByTagNameNS(V, 'fill')[0], ts = styleOf(tp);
  return { ...base, text: tp.getAttribute('string') ?? '', font: (ts['font-family'] ?? 'Arial').replace(/["']|&quot;/g, ''), color: colorOf(sh.getAttribute('fillcolor')), opacity: r2(frac(f?.getAttribute('opacity') ?? null, 1)) };
}
/** Bỏ hình mờ khỏi một phần đầu trang (giữ nguyên mọi thứ khác) */
export function stripWatermark(xml: string): string {
  if (!MARK.test(xml)) return xml;
  const d = new DOMParser().parseFromString(xml, 'application/xml');
  for (const s of shapesOf(d)) {
    let e: Element = s; while (e.parentElement && e.localName !== 'r') e = e.parentElement;
    if (e.localName !== 'r') continue;
    // điều khiển nội dung chỉ chứa hình mờ (thư viện Watermarks) → bỏ cả vỏ
    let top: Element = e;
    for (let p = e.parentElement; p && (p.localName === 'sdtContent' || p.localName === 'sdt'); p = p.parentElement) if (p.localName === 'sdt') { if (Array.from(p.getElementsByTagNameNS('*', 'r')).length === 1) top = p; break; }
    top.remove();
  }
  return new XMLSerializer().serializeToString(d);
}

/* ---------- ghi ---------- */
let seq = 0;
function pictRun(w: Watermark, area: { w: number; h: number }, rid?: string): string {
  const s = w.img ? { w: w.w ?? 300, h: w.h ?? 200 } : w.w && w.h ? { w: w.w, h: w.h } : textSize(w, area.w, area.h), n = ++seq, rel = w.page ? 'page' : 'margin';
  const style = `position:absolute;margin-left:0;margin-top:0;width:${s.w}pt;height:${s.h}pt;${w.rot ? `rotation:${w.rot};` : ''}z-index:-251658240;mso-position-horizontal:center;mso-position-horizontal-relative:${rel};mso-position-vertical:center;mso-position-vertical-relative:${rel}`;
  const inner = w.img
    ? `<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype><v:shape id="WordPictureWatermark${n}" o:spid="_x0000_s${2048 + n}" type="#_x0000_t75" style="${style}" o:allowincell="f"><v:imagedata r:id="${rid}" o:title=""${w.wash ? ' gain="19661f" blacklevel="22938f"' : ''}/></v:shape>`
    : `<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype><v:shape id="PowerPlusWaterMarkObject${n}" o:spid="_x0000_s${2048 + n}" type="#_x0000_t136" style="${style}" o:allowincell="f" fillcolor="${esc(w.color.toLowerCase())}" stroked="f"><v:fill opacity="${r2(w.opacity)}"/><v:textpath style="font-family:&quot;${esc(w.font)}&quot;;font-size:1pt" string="${esc(w.text)}"/></v:shape>`;
  return `<w:r xmlns:v="${V}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="${REL_NS}" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:noProof/></w:rPr><w:pict>${inner}</w:pict></w:r>`;
}
/** đặt một đoạn chạy vào đoạn văn đầu tiên của phần đầu trang */
function putRun(xml: string, run: string): string {
  const P = /<w:p(?:\s[^>]*)?(\/)?>/.exec(xml);
  if (!P) return xml.replace(/(<w:hdr\b[^>]*?)\/>\s*$/, '$1></w:hdr>').replace(/<\/w:hdr>\s*$/, `<w:p>${run}</w:p></w:hdr>`);
  const at = P.index + P[0].length;
  if (P[1]) return xml.slice(0, P.index) + P[0].replace(/\/>$/, '>') + run + '</w:p>' + xml.slice(at);
  const pr = /^\s*<w:pPr\s*\/>|^\s*<w:pPr\b[\s\S]*?<\/w:pPr>/.exec(xml.slice(at)), k = at + (pr ? pr[0].length : 0);
  return xml.slice(0, k) + run + xml.slice(k);
}
export const sameWm = (a: Watermark | null, b: Watermark | null) => {
  const k = (w: Watermark | null) => w && JSON.stringify([w.text, w.img, w.wash ?? false, w.img ? '' : w.font, w.img ? '' : w.color.toUpperCase(), w.img ? 1 : r2(w.opacity), w.rot, w.w, w.h, !!w.page]);
  return k(a) === k(b);
};
const EMPTY_HDR = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:hdr ${NS_DECL}><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr></w:p></w:hdr>`;

export interface WmPkg {
  /** phần (đường dẫn trong gói) → nội dung */
  get: (path: string) => string | undefined; set: (path: string, xml: string) => void;
  /** r:id trong document.xml → đường dẫn phần */
  path: (rid: string) => string | undefined; addHeader: (name: string) => string;
  img: (part: string) => (rid: string) => string | undefined; addImg: (part: string, src: string) => string;
  evenOdd: boolean; area: { w: number; h: number };
  /** chỉ ghép vào các phần này (hình mờ không đổi kể từ lúc mở: đầu trang gốc giữ nguyên, chỉ phần dựng lại cần ghép) */
  only?: (path: string) => boolean;
}
/** Ghép hình mờ vào mọi đầu trang mà các section đang dùng. Section đầu chưa có đầu trang thì thêm một đầu trang trống như Word. Trả về document.xml mới */
export function putWatermark(doc: string, wm: Watermark | null, k: WmPkg): string {
  const used = new Set<string>(), live: Record<string, string | undefined> = {};
  let made = 0;
  const out = doc.replace(/<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g, (sp, off: number) => {
    if (/<w:sectPrChange\b/.test(doc.slice(Math.max(0, off - 400), off)) && doc.lastIndexOf('<w:sectPrChange', off) > doc.lastIndexOf('</w:sectPrChange>', off)) return sp; // section cũ trong dấu theo dõi
    for (const m of sp.matchAll(/<w:headerReference\b[^>]*>/g)) { const T = /w:type="(\w+)"/.exec(m[0])?.[1] ?? 'default', id = /\s[\w.-]+:id="([^"]*)"/.exec(m[0])?.[1]; if (id) live[T] = k.path(id); }
    const need = ['default', ...(/<w:titlePg(?:\s*\/>|\s+w:val="(?:1|true|on)")/.test(sp) ? ['first'] : []), ...(k.evenOdd ? ['even'] : [])];
    let add = '';
    for (const T of need) {
      if (!live[T] && wm && !k.only) { const name = `header_wm${++made}.xml`, rid = k.addHeader(name); live[T] = 'word/' + name; k.set(live[T]!, EMPTY_HDR); add += `<w:headerReference w:type="${T}" r:id="${rid}"/>`; }
      if (live[T]) used.add(live[T]!);
    }
    return add ? (/\/>$/.test(sp) && !/<\/w:sectPr>$/.test(sp) ? sp.replace(/\/>$/, `>${add}</w:sectPr>`) : sp.replace(/^<w:sectPr\b[^>]*>/, (o) => o + add)) : sp;
  });
  for (const p of used) {
    const x = k.get(p); if (!x || (k.only && !k.only(p))) continue;
    const old = readWatermark(x, k.img(p));
    if (old ? sameWm(old, wm) : !wm && !MARK.test(x)) continue;
    const y = stripWatermark(x);
    k.set(p, wm ? putRun(y, pictRun(wm, k.area, wm.img ? k.addImg(p, wm.img) : undefined)) : y);
  }
  return out;
}
/** Màu trang: đặt hoặc bỏ w:background trong document.xml */
export function putBackground(doc: string, color: string | null): string {
  const has = /<w:background\b[^>]*?(?:\/>|>[\s\S]*?<\/w:background>)/;
  const cur = /<w:background\b[^>]*?w:color="([0-9A-Fa-f]{6})"/.exec(doc)?.[1];
  if (color ? cur?.toUpperCase() === color.slice(1).toUpperCase() : !cur) return doc;
  const x = doc.replace(has, '');
  return color ? x.replace(/(<w:body\b)/, `<w:background w:color="${color.slice(1).toUpperCase()}"/>$1`) : x;
}
/** Cờ hiện màu trang trong settings.xml (đứng ngay sau w:view, w:zoom… – trước w:trackRevisions) */
export function putBgFlag(settings: string, on: boolean): string {
  const x = settings.replace(/<w:displayBackgroundShape\b[^>]*\/>/g, '');
  if (!on) return x;
  const lead = /^([\s\S]*?<w:settings\b[^>]*>(?:\s*<w:(?:writeProtection|view|zoom|removePersonalInformation|removeDateAndTime|doNotDisplayPageBoundaries)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:\w+>))*)/.exec(x);
  return lead ? lead[1] + '<w:displayBackgroundShape/>' + x.slice(lead[1].length) : x;
}
export const readBackground = (doc: Element | null, settings: Element | null): string | null => {
  const bg = doc && Array.from(doc.children).find((e) => e.localName === 'background'), c = bg?.getAttributeNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'color') ?? '';
  const f = settings && Array.from(settings.children).find((e) => e.localName === 'displayBackgroundShape');
  return bg && f && !/^(0|false|off)$/.test(f.getAttributeNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'val') ?? '') && /^[0-9a-f]{6}$/i.test(c) && c.toUpperCase() !== 'FFFFFF' ? '#' + c.toUpperCase() : null;
};
export async function imgsOfPart(zip: JSZip, part: string): Promise<Map<string, string>> {
  const m = new Map<string, string>(), f = zip.file(relsPath(part)); if (!f) return m;
  const MT: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' };
  for (const r of (await f.async('string')).matchAll(/<Relationship\b[^>]*>/g)) {
    const id = /\sId="([^"]*)"/.exec(r[0])?.[1], t = /\sTarget="([^"]*)"/.exec(r[0])?.[1], mt = MT[t?.split('.').pop()?.toLowerCase() ?? ''];
    if (!id || !t || !mt) continue;
    const g = zip.file(t.startsWith('/') ? t.slice(1) : 'word/' + t.replace(/^\.\//, '')); if (g) m.set(id, `data:${mt};base64,${bytesToB64(await zipBytes(g))}`);
  }
  return m;
}
