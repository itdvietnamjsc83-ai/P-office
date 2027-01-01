/* Đồ họa vector trong Writer (biểu tượng, sơ đồ, ảnh SVG): trên trang là ảnh PNG nét gấp bốn, bản SVG gốc đi kèm ở data-svg (base64).
   Lưu DOCX như Word: ảnh PNG kèm asvg:svgBlip nên Word 2016+ hiện nét vector và đổi màu được, bản cũ hiện PNG.
   Sơ đồ ghi thêm nội dung (loại, từng ô, màu) ngay trong thẻ svg để mở lại vẫn sửa tiếp được. */
export type DiagramKind = 'process' | 'cycle' | 'hierarchy' | 'list';
export interface DiagramSpec { k: DiagramKind; t: string[]; c: string }
const KINDS = ['process', 'cycle', 'hierarchy', 'list'];
const MAX = 400_000;

const utf = (s: string) => { let o = ''; const b = new TextEncoder().encode(s); for (let i = 0; i < b.length; i += 8192) o += String.fromCharCode(...b.subarray(i, i + 8192)); return btoa(o); };
export const packSvg = utf;
export function unpackSvg(d: string | null | undefined): string {
  if (!d) return '';
  try { return new TextDecoder().decode(Uint8Array.from(atob(d), (c) => c.charCodeAt(0))); } catch { return ''; }
}
export const svgOf = (el: Element) => unpackSvg(el.getAttribute('data-svg'));
const parse = (svg: string) => { const d = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement; return d.localName === 'svg' ? d : null; };
const out = (el: Element) => new XMLSerializer().serializeToString(el);

/** chuẩn hóa: có xmlns, có width/height (Word và <img> cần) */
export function fixSvg(svg: string, w = 0, h = 0): { svg: string; w: number; h: number } | null {
  const e = parse(/\sxmlns=/.test(svg.slice(0, 600)) ? svg : svg.replace(/<svg\b/, '<svg xmlns="http://www.w3.org/2000/svg"')); if (!e) return null;
  const vb = (e.getAttribute('viewBox') ?? '').split(/[\s,]+/).map(Number);
  const num = (n: string) => { const v = e.getAttribute(n) ?? ''; return /^[\d.]+(px)?$/.test(v) ? parseFloat(v) : 0; };
  const W = w || num('width') || vb[2] || 300, H = h || num('height') || vb[3] || 150;
  if (vb.length !== 4) e.setAttribute('viewBox', `0 0 ${W} ${H}`);
  e.setAttribute('width', String(W)); e.setAttribute('height', String(H));
  return { svg: out(e), w: W, h: H };
}
/** PNG nền trong suốt, nét gấp bốn (sơ đồ lớn gấp ba) để phóng to và in vẫn rõ */
export async function gfxPng(svg: string, w: number, h: number): Promise<string> {
  const im = new Image(); im.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg); await im.decode();
  const k = Math.min(w * h > 60_000 ? 3 : 4, 6000 / Math.max(w, h)), cv = document.createElement('canvas');
  cv.width = Math.max(1, Math.round(w * k)); cv.height = Math.max(1, Math.round(h * k));
  cv.getContext('2d')!.drawImage(im, 0, 0, cv.width, cv.height); return cv.toDataURL('image/png');
}
/** đổi mọi màu nét và màu tô của hình (biểu tượng một màu) */
export function tintSvg(svg: string, color: string): string {
  const e = parse(svg); if (!e) return svg;
  let n = 0;
  for (const x of [e, ...Array.from(e.querySelectorAll('*'))]) for (const a of ['fill', 'stroke']) {
    const st = (x as SVGElement).style?.getPropertyValue(a); if (st && st !== 'none') { (x as SVGElement).style.setProperty(a, color); n++; }
    const v = x.getAttribute(a); if (v && v !== 'none' && !v.startsWith('url(')) { x.setAttribute(a, color); n++; }
  }
  if (!n) e.setAttribute('fill', color);
  return out(e);
}
export const tagDiagram = (svg: string, s: DiagramSpec) => { const e = parse(svg); if (!e) return svg; e.setAttribute('data-po-diagram', JSON.stringify(s)); return out(e); };
export function diagramOf(el: Element | null | undefined): DiagramSpec | null {
  if (!el?.hasAttribute('data-svg')) return null;
  const m = parse(svgOf(el))?.getAttribute('data-po-diagram'); if (!m) return null;
  try { const s = JSON.parse(m) as DiagramSpec; return KINDS.includes(s.k) && Array.isArray(s.t) ? { k: s.k, t: s.t.map(String).slice(0, 8), c: /^#[0-9a-f]{6}$/i.test(s.c) ? s.c : '#3C81B5' } : null; } catch { return null; }
}
/** thay hình của ảnh đang có; bỏ mã giữ XML gốc để lần lưu sau ghi hình mới. Cỡ giữ tỉ lệ phóng đang dùng */
export async function setGfx(img: HTMLElement, svg0: string): Promise<boolean> {
  const f = fixSvg(svg0), old = fixSvg(svgOf(img)); if (!f) return false;
  const png = await gfxPng(f.svg, f.w, f.h), k = old ? (parseFloat(img.style.width) || old.w) / old.w : 1;
  img.setAttribute('src', png); img.setAttribute('data-svg', packSvg(f.svg)); img.removeAttribute('data-kobj');
  if (!old || old.w !== f.w || old.h !== f.h) { img.style.width = Math.round(f.w * k) + 'px'; img.style.height = Math.round(f.h * k) + 'px'; }
  return true;
}
/** chữ SVG trong địa chỉ data: */
export async function svgText(src: string): Promise<string> {
  const i = src.indexOf(','); if (i < 0) return '';
  return /;base64$/i.test(src.slice(0, i)) ? unpackSvg(src.slice(i + 1)) : decodeURIComponent(src.slice(i + 1));
}
/** SVG lớn quá thì chỉ giữ ảnh PNG */
export const svgAttr = (svg: string) => { const s = packSvg(svg); return s.length <= MAX ? ` data-svg="${s}"` : ''; };
