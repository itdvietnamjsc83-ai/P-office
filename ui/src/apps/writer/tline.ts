/* Đường kẻ của bảng như một đối tượng (duyệt 31/12/2026): bấm vào đường thì tô đậm đúng đường đó, chuột phải đổi kiểu nét, độ dày, màu, bỏ đường.
   Một đường = ranh giới thứ `at` của lưới ô theo chiều ngang (h) hoặc dọc (v); seg = đoạn ứng với ô vừa bấm. */
import { gridOf } from './TableTools';
import type { CssLine, Line } from './obj-borders';

type Cell = HTMLTableCellElement;
type Side = 'top' | 'bottom' | 'left' | 'right';
export type TLine = { t: HTMLTableElement; axis: 'h' | 'v'; at: number; seg: [number, number] };
/** cạnh ô này; cả đường; mọi đường cùng chiều; mọi đường của bảng */
export type TLineScope = 'seg' | 'line' | 'axis' | 'all';

/** Đường kẻ ở gần (x, y), cách không quá slop điểm ảnh màn hình; không có thì null */
export function lineAt(cell: Cell, x: number, y: number, slop: number): TLine | null {
  const t = cell.closest('table') as HTMLTableElement | null; if (!t) return null;
  // hàng thấp, cột hẹp (thu nhỏ trang trên điện thoại): vùng bấm của đường không lấn quá một phần năm ô; slop ≥ 6 = bấm đúng tay nắm kéo của đường
  const rs = Array.from(cell.getClientRects()), sh = (r: DOMRect) => (slop >= 6 ? slop : Math.min(slop, r.height / 5)), sv = (r: DOMRect) => (slop >= 6 ? slop : Math.min(slop, r.width / 5));
  if (!rs.some((r) => Math.min(Math.abs(y - r.top), Math.abs(y - r.bottom)) <= sh(r) || Math.min(Math.abs(x - r.left), Math.abs(x - r.right)) <= sv(r))) return null;
  const { pos } = gridOf(t), b = pos.get(cell); if (!b) return null;
  let best: { d: number; l: TLine } | null = null;
  for (const r of rs) {
    if (x < r.left - slop || x > r.right + slop || y < r.top - slop || y > r.bottom + slop) continue;
    const put = (d: number, axis: 'h' | 'v', at: number, seg: [number, number]) => { if (d <= (axis === 'h' ? sh(r) : sv(r)) && (!best || d < best.d)) best = { d, l: { t, axis, at, seg } }; };
    put(Math.abs(y - r.top), 'h', b.r0, [b.c0, b.c1]); put(Math.abs(y - r.bottom), 'h', b.r1 + 1, [b.c0, b.c1]);
    put(Math.abs(x - r.left), 'v', b.c0, [b.r0, b.r1]); put(Math.abs(x - r.right), 'v', b.c1 + 1, [b.r0, b.r1]);
  }
  return (best as { l: TLine } | null)?.l ?? null;
}
/** các cạnh ô nằm trên đường (cả hai phía của đường, vì bảng gộp viền: nét của ô kề cũng hiện) */
export function lineSides(l: TLine, scope: TLineScope): [Cell, Side][] {
  const { grid, pos } = gridOf(l.t), out: [Cell, Side][] = [];
  for (const [c, b] of pos) {
    const ed: [Side, 'h' | 'v', number, number, number][] = [['top', 'h', b.r0, b.c0, b.c1], ['bottom', 'h', b.r1 + 1, b.c0, b.c1], ['left', 'v', b.c0, b.r0, b.r1], ['right', 'v', b.c1 + 1, b.r0, b.r1]];
    for (const [sd, ax, at, a, z] of ed) {
      if (scope === 'all' || (ax === l.axis && (scope === 'axis' || (at === l.at && (scope === 'line' || (a <= l.seg[1] && z >= l.seg[0])))))) out.push([c, sd]);
    }
  }
  return out;
}
const hexOf = (c: string) => { const m = c.match(/[\d.]+/g); return m ? '#' + m.slice(0, 3).map((x) => Math.round(+x).toString(16).padStart(2, '0')).join('').toUpperCase() : '#000000'; };
export function sideLine(c: HTMLElement, sd: Side): Line | null {
  const cs = getComputedStyle(c), st = cs.getPropertyValue(`border-${sd}-style`), w = c.style.getPropertyValue(`border-${sd}-width`) || cs.getPropertyValue(`border-${sd}-width`);
  if (!st || st === 'none' || st === 'hidden' || !parseFloat(w)) return null;
  const pt = (w.endsWith('pt') ? parseFloat(w) : w === '1px' ? 0.5 : parseFloat(w) * 0.75) / (st === 'double' ? 3 : 1);
  return { style: st as CssLine, color: hexOf(cs.getPropertyValue(`border-${sd}-color`)), width: Math.round(pt * 100) / 100 };
}
/** nét đang có của đường (lấy ở đoạn vừa bấm) */
export const lineNow = (l: TLine): Line | null => { for (const [c, sd] of lineSides(l, 'seg')) { const v = sideLine(c, sd); if (v) return v; } return null; };
/** Đổi nét: d = null là bỏ đường; chỉ đổi thuộc tính ghi trong d, còn lại giữ như từng cạnh đang có */
export function setLine(l: TLine, scope: TLineScope, d: Partial<Line> | null) {
  const now = lineNow(l) ?? { style: 'solid' as CssLine, color: '#000000', width: 0.5 }, sides = lineSides(l, scope), cur = sides.map(([c, sd]) => sideLine(c, sd));
  sides.forEach(([c, sd], i) => {
    const n = d ? { ...(cur[i] ?? now), ...d } : null;
    c.style.setProperty('border-' + sd, n ? `${n.style === 'double' ? n.width * 3 : n.width}pt ${n.style} ${n.color}` : 'none');
  });
  if (d) l.t.removeAttribute('data-nb');
}
/** khung chữ nhật (tọa độ màn hình) của các đoạn thuộc đường để tô đậm; đoạn liền nhau nối thành một */
export function lineRects(l: TLine, scope: TLineScope): { x: number; y: number; w: number; h: number }[] {
  const out: { x: number; y: number; w: number; h: number }[] = [];
  for (const [c, sd] of lineSides(l, scope)) {
    const rs = Array.from(c.getClientRects()), r = sd === 'bottom' ? rs[rs.length - 1] : rs[0]; if (!r) continue;
    const list = sd === 'top' || sd === 'bottom' ? [{ x: r.left, y: sd === 'top' ? r.top : r.bottom, w: r.width, h: 0 }] : rs.map((q) => ({ x: sd === 'left' ? q.left : q.right, y: q.top, w: 0, h: q.height }));
    for (const q of list) { if (!out.some((o) => Math.abs(o.x - q.x) < 3 && Math.abs(o.y - q.y) < 3 && Math.abs(o.w - q.w) < 3 && Math.abs(o.h - q.h) < 3)) out.push(q); }
  }
  return out;
}
/** đường cách mép trên (mép trái) một hàng, cột: bấm trên tay nắm kéo của bảng */
export const lineOfEdge = (t: HTMLTableElement, axis: 'h' | 'v', at: number, k: number): TLine => { const { grid, pos } = gridOf(t), c = axis === 'h' ? grid[Math.min(at, grid.length - 1)]?.[k] : grid[k]?.[Math.min(at, grid[k].length - 1)], b = c && pos.get(c); return { t, axis, at, seg: b ? (axis === 'h' ? [b.c0, b.c1] : [b.r0, b.r1]) : [k, k] }; };
