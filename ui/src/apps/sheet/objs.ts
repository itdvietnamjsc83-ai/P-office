/* Đối tượng nổi trên lưới (ảnh, biểu đồ, slicer, nét vẽ) lưu tọa độ px, nhưng khi chèn/xóa hàng cột hoặc đổi cỡ hàng cột
   thì phải đi theo ô nằm dưới nó như Excel:
   - 'two': dời và co giãn theo ô (mặc định của biểu đồ);
   - 'one': chỉ dời, giữ kích thước (mặc định của ảnh; slicer, nét vẽ cũng vậy);
   - 'abs': đứng yên.
   Ẩn/hiện hàng cột (kể cả lọc) không làm đối tượng dời hay co lại. */
import { CW, RH, type SheetData } from './model';

type Axis = 'row' | 'col';
export type Geo = Pick<SheetData, 'colW' | 'rowH' | 'defColW' | 'defRowH'>;
export const geoOf = (s: SheetData): Geo => ({ colW: s.colW, rowH: s.rowH, defColW: s.defColW, defRowH: s.defRowH });
const hasObjs = (s: SheetData) => !!(s.charts?.length || s.pics?.length || s.slicers?.length || s.ink?.length);
const SHIFTED = new WeakSet<SheetData>();

const sizer = (g: Geo, axis: Axis) => (axis === 'col' ? (k: number) => g.colW?.[k] ?? g.defColW ?? CW : (k: number) => g.rowH?.[k] ?? g.defRowH ?? RH);
/** px → hàng/cột và khoảng lệch trong hàng/cột đó */
function at(size: (k: number) => number, px: number, max: number): [number, number] {
  let p = Math.max(0, px); for (let k = 0; k < max; k++) { const w = size(k); if (p < w) return [k, p]; p -= w; }
  return [max, p];
}
const start = (size: (k: number) => number, k: number) => { let p = 0; for (let i = 0; i < k; i++) p += size(i); return p; };

/** Đặt lại vị trí đối tượng của `s` theo ô: `old` là cỡ hàng cột trước khi sửa, `to` là chỉ số mới của hàng/cột (-1 = đã xóa) */
export function moveObjs(s: SheetData, old: Geo, axis: Axis, to?: (k: number) => number) {
  if (to) SHIFTED.add(s);
  if (!hasObjs(s)) return;
  const a = sizer(old, axis), b0 = sizer(geoOf(s), axis), max = axis === 'col' ? 16384 : 1048576;
  // ẩn/hiện: coi như cỡ không đổi
  const b = to ? b0 : (k: number) => { const n = b0(k), o = a(k); return (n <= 0) !== (o <= 0) ? o : n; };
  /** end: mép sau của đối tượng, tính theo điểm ảnh cuối cùng nằm trong đối tượng */
  const map = (px: number, end = false) => {
    const e = end ? 1 : 0; const [k, off] = at(a, px - e, max); let n = to ? to(k) : k, o = off;
    if (n < 0) { let j = k; while (j < max && n < 0) n = to!(++j); if (n < 0) return px; o = 0; if (end) return start(b, n); }
    return start(b, n) + Math.min(o, Math.max(0, b(n) - e)) + e;
  };
  /** [vị trí, kích thước] mới */
  const fit = (p: number, size: number, place: 'one' | 'two' | 'abs' | undefined): [number, number] => {
    if (place === 'abs' || p < 0) return [p, size];
    const q = Math.round(map(p)); if (place !== 'two') return [q, size];
    const w = Math.round(map(p + size, true)) - q; return [q, w >= 8 ? w : size]; // mọi hàng dưới đối tượng bị xóa: giữ kích thước, không bẹp thành vạch
  };
  if (s.charts) s.charts = s.charts.map((c) => {
    const pl = c.place ?? 'two';
    if (axis === 'col') { const [x, w] = fit(c.x - 40, c.spec.w, pl); return x + 40 === c.x && w === c.spec.w ? c : { ...c, x: x + 40, spec: { ...c.spec, w } }; }
    const [y, h] = fit(c.y - 24, c.spec.h, pl); return y + 24 === c.y && h === c.spec.h ? c : { ...c, y: y + 24, spec: { ...c.spec, h } };
  });
  if (s.pics) s.pics = s.pics.map((p) => {
    const pl = p.place ?? 'one';
    if (axis === 'col') { const [x, w] = fit(p.x, p.w, pl); return { ...p, x, w }; }
    const [y, h] = fit(p.y, p.h, pl); return { ...p, y, h };
  });
  if (s.slicers) s.slicers = s.slicers.map((q) => (axis === 'col' ? { ...q, x: fit(q.x, q.w, 'one')[0] } : { ...q, y: fit(q.y, q.h, 'one')[0] }));
  if (s.ink) { const i = axis === 'col' ? 0 : 1; s.ink = s.ink.map((st) => { let m = Infinity; for (const q of st.pts) m = Math.min(m, q[i]); const d = Math.round(map(m)) - m; return d ? { ...st, pts: st.pts.map((q) => (i ? [q[0], q[1] + d] : [q[0] + d, q[1]]) as [number, number]) } : st; }); }
}
/** Sau một lần sửa: hàng/cột đổi cỡ thì đối tượng đi theo (chèn/xóa hàng cột đã tự lo ở shiftSheet) */
export function followSize(old: SheetData, s: SheetData) {
  if (SHIFTED.has(s) || !hasObjs(s) || !hasObjs(old)) return;
  const diff = (m?: Record<number, number>, n?: Record<number, number>) => { const p = m ?? {}, q = n ?? {}; for (const k in p) if (p[k] !== q[k]) return true; for (const k in q) if (p[k] !== q[k]) return true; return false; };
  if (diff(old.colW, s.colW)) moveObjs(s, geoOf(old), 'col');
  if (diff(old.rowH, s.rowH)) moveObjs(s, geoOf(old), 'row');
}
