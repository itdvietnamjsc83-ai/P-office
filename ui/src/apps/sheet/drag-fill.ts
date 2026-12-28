/* Kéo ô vuông ở góc vùng chọn (điền, hoặc kéo ngược vào trong để xóa) như Excel: tính vùng sẽ đổi khi đang kéo và ghi kết quả khi thả. */
import { addr, shiftFormula } from '../formula';
import { cfPaste, cfSlice } from './cf';
import { fillKinds, fillSeries, type SeriesMode } from './fill';
import type { Rect, SheetData, Style } from './model';
import { isDateCode } from '../numfmt';
import { validPaste, validSlice } from './valid';

export type FillMode = SeriesMode | 'formats' | 'noformats';
export type FillDir = 'down' | 'up' | 'left' | 'right';
/** all: vùng có viền đậm khi kéo; tgt: các ô sẽ được điền (dir) hoặc xóa (clear) */
export type FillPlan = { all: Rect; tgt: Rect; dir: FillDir | 'clear' };

/** Con trỏ đang ở ô (r, c): kéo ra ngoài theo chiều xa hơn thì điền, kéo vào trong vùng chọn thì xóa phần chừa ra. h, w: cỡ một ô để so hai chiều */
export function fillPlan(s: Rect, r: number, c: number, h = 1, w = 1): FillPlan | null {
  const dy = r > s.r1 ? r - s.r1 : r < s.r0 ? r - s.r0 : 0, dx = c > s.c1 ? c - s.c1 : c < s.c0 ? c - s.c0 : 0;
  if (dy || dx) {
    if (Math.abs(dy) * h >= Math.abs(dx) * w) return dy > 0 ? { dir: 'down', all: { ...s, r1: r }, tgt: { ...s, r0: s.r1 + 1, r1: r } } : { dir: 'up', all: { ...s, r0: r }, tgt: { ...s, r0: r, r1: s.r0 - 1 } };
    return dx > 0 ? { dir: 'right', all: { ...s, c1: c }, tgt: { ...s, c0: s.c1 + 1, c1: c } } : { dir: 'left', all: { ...s, c0: c }, tgt: { ...s, c0: c, c1: s.c0 - 1 } };
  }
  const iy = s.r1 - r, ix = s.c1 - c; if (!iy && !ix) return null;
  return iy * h >= ix * w ? { dir: 'clear', all: s, tgt: { ...s, r0: r + 1 } } : { dir: 'clear', all: s, tgt: { ...s, c0: c + 1 } };
}

const isDateFmt = (s: Style | undefined) => s?.fmt === 'date' || (!!s?.fmt?.startsWith('c:') && isDateCode(s.fmt.slice(2)));
const range = (a: number, z: number) => Array.from({ length: Math.max(0, z - a + 1) }, (_, i) => a + i);
const inside = (m: Rect, x: Rect) => m.r0 >= x.r0 && m.r1 <= x.r1 && m.c0 >= x.c0 && m.c1 <= x.c1;
export const touches = (m: Rect, x: Rect) => m.r0 <= x.r1 && m.r1 >= x.r0 && m.c0 <= x.c1 && m.c1 >= x.c0;
/** ô nằm trong ô gộp mà không phải góc trên trái (không chứa nội dung) */
export function coveredCells(merges: Rect[] | undefined, x: Rect): Set<string> | null {
  const out = new Set<string>();
  merges?.forEach((m) => { if (touches(m, x)) for (let r = Math.max(m.r0, x.r0); r <= Math.min(m.r1, x.r1); r++) for (let c = Math.max(m.c0, x.c0); c <= Math.min(m.c1, x.c1); c++) if (r !== m.r0 || c !== m.c0) out.add(addr(r, c)); });
  return out.size ? out : null;
}

/** các dãy nguồn (mỗi cột khi điền dọc, mỗi hàng khi điền ngang) để biết có nối tiếp được không */
export function sourceKinds(S: SheetData, src: Rect, byRow: boolean) {
  const all = { series: false, dates: false, auto: false };
  for (const x of byRow ? range(src.c0, src.c1) : range(src.r0, src.r1)) {
    const cells = (byRow ? range(src.r0, src.r1) : range(src.c0, src.c1)).map((k) => S.cells[byRow ? addr(k, x) : addr(x, k)]);
    const k = fillKinds(cells.map((y) => y?.v ?? ''), (i) => isDateFmt(cells[i]?.s));
    all.series ||= k.series; all.dates ||= k.dates; all.auto ||= k.auto;
  }
  return all;
}

/** Ghi kết quả điền vào trang S. hidden: hàng đang bị Lọc ẩn (bỏ qua như Excel) */
export function applyFill(S: SheetData, src: Rect, plan: FillPlan, mode: FillMode, hidden?: (r: number) => boolean) {
  const { tgt, dir } = plan; if (dir === 'clear') return;
  const byRow = dir === 'down' || dir === 'up', back = dir === 'up' || dir === 'left';
  const vis = (l: number[]) => (byRow && hidden ? l.filter((r) => !hidden(r)) : l);
  const from = vis(byRow ? range(src.r0, src.r1) : range(src.c0, src.c1)), to = vis(byRow ? range(tgt.r0, tgt.r1) : range(tgt.c0, tgt.c1)), L = from.length;
  if (back) to.reverse(); if (!L || !to.length) return;
  const own = mode === 'noformats' ? [] : (S.merges ?? []).filter((m) => inside(m, src));
  const skip = own.length ? null : coveredCells(S.merges, tgt);
  if (own.length) S.merges = S.merges!.filter((m) => !touches(m, tgt));
  for (const x of byRow ? range(src.c0, src.c1) : range(src.r0, src.r1)) {
    const at = (k: number) => (byRow ? addr(k, x) : addr(x, k)), cells = from.map((k) => S.cells[at(k)]);
    const vals = mode === 'formats' ? [] : fillSeries(cells.map((y) => y?.v ?? ''), to.length, back, (i) => isDateFmt(cells[i]?.s), mode === 'noformats' ? 'auto' : mode);
    to.forEach((k, n) => {
      const a = at(k); if (skip?.has(a)) return;
      const i = back ? L - 1 - (n % L) : n % L, s = cells[i], d = k - from[i], cur = S.cells[a];
      if (mode === 'formats') { if (cur || s?.s) S.cells[a] = { ...(cur ?? { v: '' }), s: s?.s }; return; }
      const v = s?.v.startsWith('=') ? shiftFormula(s.v, byRow ? d : 0, byRow ? 0 : d) : vals[n];
      S.cells[a] = { v, s: mode === 'noformats' ? cur?.s : s?.s };
    });
  }
  if (mode === 'noformats') return;
  // ô gộp, định dạng có điều kiện, xác thực dữ liệu của vùng nguồn đi theo từng lượt lặp trọn vẹn
  const size = byRow ? src.r1 - src.r0 + 1 : src.c1 - src.c0 + 1, room = byRow ? tgt.r1 - tgt.r0 + 1 : tgt.c1 - tgt.c0 + 1;
  if (own.length) for (let k = 1; k * size <= room; k++) { const d = (back ? -k : k) * size; own.forEach((m) => S.merges!.push(byRow ? { ...m, r0: m.r0 + d, r1: m.r1 + d } : { ...m, c0: m.c0 + d, c1: m.c1 + d })); }
  const cf = cfSlice(S.cf, src); if (cf.length || S.cf?.length) { const n = cfPaste(S.cf, cf, src, tgt); if (n.length) S.cf = n; else delete S.cf; }
  if (mode === 'formats') return;
  const vd = validSlice(S.valid, src); if (vd.length) S.valid = validPaste(S.valid, vd, src, tgt);
}
