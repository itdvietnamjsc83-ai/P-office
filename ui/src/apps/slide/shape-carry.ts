/* Mang hình vẽ giữa Sheet, Slide, Writer qua bộ nhớ tạm: thuộc tính data-po-shapes chứa hình theo px 96 dpi, dán ở đâu cũng còn sửa được. */
import { inlineBlobs } from '../../shell/blobs';
import { plainOf } from './rich';
import { lineWith } from './shape-style';
import type { Para, Rich, Run, Shape } from './model';

const GEOM: Partial<Record<Shape['kind'], string>> = { rect: 'rect', text: 'rect', ellipse: 'ellipse', arrow: 'rightArrow', star: 'star5', triangle: 'triangle', line: 'line' };
/** px của Sheet, Writer trên 1 pt */
export const PT96 = 4 / 3;
const r2 = (v: number) => Math.round(v * 100) / 100;
const richBy = (r: Rich, k: number): Rich => ({
  ...r, ptPx: r.ptPx * k, ins: r.ins.map((v) => r2(v * k)) as Rich['ins'], lRaw: undefined,
  // định dạng của tệp cũ (theo chủ đề) không đi theo được: ghi lại đủ cỡ, màu, phông đang hiện
  paras: r.paras.map((p): Para => ({ ...p, marL: r2(p.marL * k), indent: r2(p.indent * k), pRaw: undefined, eRaw: undefined, o: undefined, own: true, runs: p.runs.map((x): Run => ({ ...x, raw: undefined, o: undefined })) })),
});
/** phóng hình k lần (cỡ, nét, lề chữ, bóng); cỡ chữ tính bằng pt giữ nguyên */
export function shapeBy(s: Shape, k: number): Shape {
  const l = s.lineX, lx = l ? lineWith({ ...l, w: r2(l.w * k) }, l.pd ? { pd: l.pd } : {}) : l;
  return {
    ...s, x: r2(s.x * k), y: r2(s.y * k), w: r2(s.w * k), h: r2(s.h * k), ...(s.lineX !== undefined ? { lineX: lx } : {}),
    ...(s.shadow ? { shadow: s.shadow.replace(/(-?[\d.]+)px/g, (_, v: string) => `${r2(+v * k)}px`) } : {}),
    ...(s.rich ? { rich: richBy(s.rich, k) } : {}), ...(s.kids ? { kids: s.kids.map((q) => shapeBy(q, k)) } : {}),
  };
}
/** bỏ phần gắn với tệp cũ */
const loose = (s: Shape): Shape => ({
  ...s, orig: undefined, kobj: undefined, kpart: undefined, sp: undefined, hrefO: undefined, hidden: undefined, prst: s.path ? s.prst : s.prst ?? GEOM[s.kind], ...(s.src ? { src: inlineBlobs(s.src) } : {}),
  ...(s.fillX?.kind === 'img' ? { fillX: { ...s.fillX, src: inlineBlobs(s.fillX.src) } } : {}), ...(s.href?.startsWith('slide:') ? { href: undefined } : {}), ...(s.rich ? { text: plainOf(s.rich) || undefined } : {}), ...(s.kids ? { kids: s.kids.map(loose) } : {}),
});
const esc = (v: string) => v.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const ok = (s: Shape): boolean => (s.kids ? s.kids.every(ok) : !s.media && !['table', 'chart', 'keep'].includes(s.kind));
/** thẻ mang hình, rỗng khi có đối tượng không mang theo kiểu này (bảng, biểu đồ, phương tiện); ptPx: px trên 1 pt của nơi chép */
export const packShapes = (l: Shape[], ptPx: number): string => (l.length && l.every(ok) ? `<span data-po-shapes="${esc(JSON.stringify(l.map((s) => shapeBy(loose(s), PT96 / ptPx))))}"></span>` : '');
/** đọc hình từ bộ nhớ tạm, đổi sang px của nơi dán */
export function unpackShapes(html: string, ptPx: number): Shape[] {
  if (!html.includes('data-po-shapes')) return [];
  try {
    const v = new DOMParser().parseFromString(html, 'text/html').querySelector<HTMLElement>('[data-po-shapes]')?.dataset.poShapes, l = JSON.parse(v ?? '[]') as Shape[];
    return Array.isArray(l) ? l.filter((s) => s && typeof s === 'object' && Number.isFinite(s.w) && Number.isFinite(s.h) && !!s.kind).map((s) => shapeBy(s, ptPx / PT96)) : [];
  } catch { return []; }
}
