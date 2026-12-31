/* Hình mới chèn vào Writer, Sheet, Slide: từ thư viện Hình khối, chữ nghệ thuật; khung hình theo chỗ vừa kéo chuột. */
import { inkOn } from './shape-style';
import { richOfPlain } from './textfmt';
import { isDrawnLine, type LibShape } from './shape-lib';
import { wordArts } from './text-fx';
import type { Rich, Shape } from './model';

/** cỡ chữ, phông, màu của nơi chèn; ptPx: px trên 1 pt của nơi đó (Sheet, Writer 4/3; trang chiếu theo khổ) */
export type Look = { accent: string; edge?: string; font: string; sz: number; ptPx: number; accents?: string[] };
export const TEXT_BOX: LibShape = { name: 'Hộp văn bản', prst: 'rect', w: 200, h: 60, text: 1 };
let N = 0; const id = () => `n${Date.now().toString(36)}${(N++).toString(36)}`;
const body = (o: Look, a: 't' | 'ctr', vert = '', fit = '') => { const e = (v: number) => Math.round((v / o.ptPx) * 12700), k = o.ptPx * 0.75; return { ins: [9.6 * k, 4.8 * k, 9.6 * k, 4.8 * k] as Rich['ins'], bRaw: `<a:bodyPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"${vert ? ` vert="${vert}"` : ''} vertOverflow="overflow" horzOverflow="overflow" wrap="square" lIns="${e(9.6 * k)}" tIns="${e(4.8 * k)}" rIns="${e(9.6 * k)}" bIns="${e(4.8 * k)}" rtlCol="0" anchor="${a}">${fit}</a:bodyPr>` }; };
/** chữ mới của hình (đoạn giữ đủ cỡ, màu, phông khi ghi) */
export function newRich(t: string, o: Look, color: string, box: boolean, vert = ''): Rich {
  const { rich } = richOfPlain(t, { sz: o.sz, font: o.font, color, algn: box ? 'l' : 'ctr', ptPx: o.ptPx, anchor: box ? 't' : 'ctr', fit: 'shape', ...body(o, box ? 't' : 'ctr', vert) });
  if (vert) rich.vert = vert; rich.paras.forEach((p) => { p.own = true; }); return rich;
}
/** hình trong thư viện; path, closed: đường vừa tự vẽ */
export function shapeOfLib(it: LibShape, o: Look, d?: { path?: string; closed?: boolean } | null): Shape {
  const k = o.ptPx * 0.75, b = { id: id(), x: 0, y: 0, w: it.w * k, h: it.h * k, name: it.name }, edge = o.edge ?? '#1F3864', ink = '#000000';
  if (it.text) return { ...b, kind: 'text', fill: '#FFFFFF', stroke: '#7F7F7F', prst: 'rect', fillX: { kind: 'solid', c: '#FFFFFF' }, lineX: { c: '#7F7F7F', w: k }, rich: newRich('', o, ink, true, it.text === 'v' ? 'vert' : '') };
  const ends = { ...(it.head ? { head: it.head } : {}), ...(it.tail ? { tail: it.tail } : {}) }, lw = 1.33 * k;
  if (isDrawnLine(it)) return { ...b, kind: 'line', fill: 'transparent', stroke: ink, prst: it.prst, ...(it.adj ? { adj: [...it.adj] } : {}), fillX: { kind: 'none' }, lineX: { c: ink, w: lw, ...ends } };
  const open = it.free ? !d?.closed : it.kind === 'line', geo = it.free ? { prst: 'custom', path: d?.path ?? 'M0,1000 L1000,0' } : { prst: it.prst, ...(it.adj ? { adj: [...it.adj] } : {}) };
  if (open) return { ...b, kind: 'rect', fill: 'transparent', stroke: ink, ...geo, fillX: { kind: 'none' }, lineX: { c: ink, w: lw } };
  return { ...b, kind: 'rect', fill: o.accent, stroke: edge, ...geo, fillX: { kind: 'solid', c: o.accent }, lineX: { c: edge, w: lw }, ...(it.free ? {} : { rich: newRich('', o, inkOn({ kind: 'solid', c: o.accent }), false) }) };
}
/** chữ nghệ thuật: hộp không tô, không viền; chữ 54 điểm (Slide 54, Sheet 40 cho vừa ô) */
export function wordArt(i: number, o: Look, text: string, sz = 54): Shape {
  const f = wordArts(o.accents)[i], k = o.ptPx, r = newRich(text, { ...o, sz }, f.fx.c, true); r.wrap = true; r.anchor = 't';
  r.paras.forEach((p) => { p.algn = 'ctr'; p.b = true; p.runs.forEach((x) => { x.b = true; x.fx = f.fx; x.color = f.fx.c; }); });
  return { id: id(), kind: 'text', x: 0, y: 0, w: Math.round(Math.max(3, text.length) * sz * 0.62 * k + 20 * k), h: Math.round(sz * 1.35 * k + 8 * k), fill: 'transparent', stroke: 'transparent', prst: 'rect', fillX: { kind: 'none' }, lineX: null, rich: r, text, name: 'Chữ nghệ thuật' };
}
