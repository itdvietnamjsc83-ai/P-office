/* Tổng phụ (Dữ liệu › Phân cấp › Tổng phụ) như Excel cho Windows:
 * tại mỗi thay đổi giá trị của một cột, chèn một hàng tổng có =SUBTOTAL(mã, vùng) cho các cột chọn, thêm hàng tổng chung,
 * dựng phân cấp 1-2-3; "Thay tổng phụ hiện tại", "Ngắt trang giữa các nhóm", "Tổng ở dưới dữ liệu"; nút Xóa tất cả. */
import { addr, colName } from '../formula';
import type { Outline, Rect, SheetData } from './model';
import { fromLevels } from './outline';

export const SUB_FNS: { code: number; name: string; grand: string }[] = [
  { code: 9, name: 'Tổng', grand: 'Tổng cộng' },
  { code: 3, name: 'Đếm', grand: 'Đếm chung' },
  { code: 1, name: 'Trung bình', grand: 'Trung bình chung' },
  { code: 4, name: 'Lớn nhất', grand: 'Lớn nhất chung' },
  { code: 5, name: 'Nhỏ nhất', grand: 'Nhỏ nhất chung' },
  { code: 6, name: 'Tích', grand: 'Tích chung' },
  { code: 2, name: 'Đếm số', grand: 'Đếm số chung' },
  { code: 7, name: 'Độ lệch chuẩn', grand: 'Độ lệch chuẩn chung' },
  { code: 8, name: 'Độ lệch chuẩn tổng thể', grand: 'Độ lệch chuẩn tổng thể chung' },
  { code: 10, name: 'Phương sai', grand: 'Phương sai chung' },
  { code: 11, name: 'Phương sai tổng thể', grand: 'Phương sai tổng thể chung' },
];
export type SubOpts = { by: number; code: number; cols: number[]; replace: boolean; pageBreak: boolean; below: boolean };

const SUB_RE = /^=\s*SUBTOTAL\s*\(/i;
/** Vùng hàng mà công thức tổng tham chiếu (cột dọc): SUBTOTAL(mã, A2:A9) hoặc SUM(A2:A9) */
const RANGE_RE = /\b(?:SUBTOTAL\s*\(\s*\d+\s*,|SUM\s*\()\s*\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)/i;

/** Hàng có tổng phụ (ô chứa =SUBTOTAL trong các cột của danh sách) */
export function subtotalRows(s: SheetData, x: Rect): number[] {
  const out: number[] = [];
  for (let r = x.r0 + 1; r <= x.r1; r++)
    for (let c = x.c0; c <= x.c1; c++) if (SUB_RE.test(s.cells[addr(r, c)]?.v ?? '')) { out.push(r); break; }
  return out;
}

/** vùng hàng [ra, rb] (từ 0) của công thức tổng trong một ô, nếu có */
export function sumRange(v: string | undefined): [number, number] | null {
  if (!v || !v.startsWith('=')) return null;
  const m = RANGE_RE.exec(v);
  if (!m || m[1].toUpperCase() !== m[3].toUpperCase()) return null;
  const a = +m[2] - 1, b = +m[4] - 1;
  return a <= b ? [a, b] : [b, a];
}

/** Phân cấp từ công thức tổng: hàng tổng ngay dưới (above: ngay trên) vùng nó cộng → vùng đó là một nhóm.
 *  rows: chỉ xét các hàng tổng trong [rows[0], rows[1]]; mức của hàng = số vùng (khác nhau) chứa nó. */
export function outlineFromFormulas(s: SheetData, above?: boolean, rows?: [number, number]): Outline[] {
  const seen = new Set<string>();
  const lv = new Map<number, number>();
  for (const [a, cell] of Object.entries(s.cells)) {
    const rg = sumRange(cell.v); if (!rg) continue;
    const m = /^([A-Z]+)(\d+)$/.exec(a); if (!m) continue;
    const r = +m[2] - 1;
    if (rows && (r < rows[0] || r > rows[1])) continue;
    if (above ? rg[0] !== r + 1 : rg[1] !== r - 1) continue; // chỉ vùng liền kề hàng tổng
    const k = rg.join(':'); if (seen.has(k)) continue; seen.add(k);
    for (let x = rg[0]; x <= rg[1]; x++) lv.set(x, (lv.get(x) ?? 0) + 1);
  }
  return fromLevels(lv);
}

type Item = { orig: number } | { kind: 'grp' | 'grand'; key: string; from: number; to: number };
export type SubPlan = {
  /** vị trí cuối (chỉ số hàng sau khi chèn) của các hàng tổng mới, tăng dần */
  inserts: { at: number; kind: 'grp' | 'grand'; key: string; d0: number; d1: number }[];
  /** hàng cuối của danh sách sau khi chèn */
  r1: number;
  /** hàng bắt đầu trang mới (Ngắt trang giữa các nhóm) */
  breaks: number[];
};

/** Lên kế hoạch chèn hàng tổng. x = danh sách (hàng đầu là tiêu đề); keyOf(r) = chữ hiển thị của ô cột "Tại mỗi thay đổi trong". */
export function planSubtotal(s: SheetData, x: Rect, o: SubOpts, keyOf: (r: number) => string): SubPlan {
  const first = x.r0 + 1;
  const subs = new Set(subtotalRows(s, x));
  const isGrand = (r: number) => { for (let c = x.c0; c <= x.c1; c++) { const rg = sumRange(s.cells[addr(r, c)]?.v); if (rg && SUB_RE.test(s.cells[addr(r, c)]!.v)) return rg[0] === first || (!o.below && rg[0] === r + 1 && rg[1] === x.r1); } return false; };
  const items: Item[] = [];
  const groups: { key: string; a: number; b: number }[] = []; // chỉ số item của nhóm chi tiết
  let cur: { key: string; a: number; b: number } | null = null;
  const flush = () => { if (cur) groups.push(cur); cur = null; };
  for (let r = first; r <= x.r1; r++) {
    if (subs.has(r)) { flush(); items.push({ orig: r }); continue; }
    const k = keyOf(r);
    if (cur && cur.key !== k) flush();
    items.push({ orig: r });
    if (!cur) cur = { key: k, a: items.length - 1, b: items.length - 1 }; else cur.b = items.length - 1;
  }
  flush();
  if (!groups.length) return { inserts: [], r1: x.r1, breaks: [] };
  // chèn hàng tổng của từng nhóm ngay dưới (hoặc ngay trên) nhóm
  const seq: Item[] = [];
  let gi = 0;
  items.forEach((it, i) => {
    const g = groups[gi], here = g && i === (o.below ? g.b : g.a), row: Item | null = here ? { kind: 'grp', key: g.key, from: -1, to: -1 } : null;
    if (row && !o.below) seq.push(row);
    seq.push(it);
    if (row && o.below) seq.push(row);
    if (here) gi++;
  });
  // hàng tổng chung: dưới cùng (trước các hàng tổng chung cũ) hoặc trên cùng (sau các hàng tổng chung cũ)
  const origAt = (it: Item) => ('orig' in it ? it.orig : -1);
  const hasGrand = [...subs].some((r) => isGrand(r) && o.cols.every((c) => c === o.by || new RegExp(`^=\\s*SUBTOTAL\\s*\\(\\s*${o.code}\\s*,`, 'i').test(s.cells[addr(r, c)]?.v ?? '')));
  if (hasGrand) { /* đã có hàng tổng chung cùng hàm, cùng cột: không thêm hàng thứ hai */ }
  else if (o.below) {
    let p = seq.length; while (p > 0 && subs.has(origAt(seq[p - 1])) && isGrand(origAt(seq[p - 1]))) p--;
    seq.splice(p, 0, { kind: 'grand', key: '', from: -1, to: -1 });
  } else {
    let p = 0; while (p < seq.length && subs.has(origAt(seq[p])) && isGrand(origAt(seq[p]))) p++;
    seq.splice(p, 0, { kind: 'grand', key: '', from: -1, to: -1 });
  }
  // vùng của từng hàng tổng theo vị trí cuối
  const pos = (i: number) => first + i;
  const inserts: SubPlan['inserts'] = [];
  const breaks: number[] = [];
  seq.forEach((it, i) => {
    if ('orig' in it) return;
    if (it.kind === 'grand') {
      const d0 = o.below ? 0 : i + 1, d1 = o.below ? i - 1 : seq.length - 1;
      inserts.push({ at: pos(i), kind: 'grand', key: '', d0: pos(d0), d1: pos(d1) });
      return;
    }
    // nhóm chi tiết liền kề hàng tổng
    let a = i, b = i;
    if (o.below) { b = i - 1; a = b; while (a - 1 >= 0 && 'orig' in seq[a - 1] && !subs.has(origAt(seq[a - 1])) && keyOf(origAt(seq[a - 1])) === it.key) a--; }
    else { a = i + 1; b = a; while (b + 1 < seq.length && 'orig' in seq[b + 1] && !subs.has(origAt(seq[b + 1])) && keyOf(origAt(seq[b + 1])) === it.key) b++; }
    inserts.push({ at: pos(i), kind: 'grp', key: it.key, d0: pos(a), d1: pos(b) });
  });
  if (o.pageBreak) {
    const grp = inserts.filter((x) => x.kind === 'grp');
    grp.forEach((g, k) => { if (k < grp.length - 1) breaks.push(o.below ? g.at + 1 : grp[k + 1].at); });
  }
  return { inserts, r1: x.r1 + inserts.length, breaks };
}

/** Ghi nội dung các hàng tổng mới (sau khi đã chèn hàng): nhãn ở cột nhóm, =SUBTOTAL ở các cột chọn, chữ đậm như Excel */
export function fillSubtotals(s: SheetData, x: Rect, o: SubOpts, plan: SubPlan) {
  const fn = SUB_FNS.find((f) => f.code === o.code) ?? SUB_FNS[0];
  // tổng phụ cũ (mức ngoài): hàng tổng mới chèn sát hàng tổng cũ nằm ngoài vùng đang cộng → nới vùng tới sát hàng tổng để giữ đúng cấp lồng nhau
  const fresh = new Set(plan.inserts.map((i) => i.at));
  for (const r of subtotalRows(s, { ...x, r1: plan.r1 })) if (!fresh.has(r)) for (let c = x.c0; c <= x.c1; c++) {
    const cell = s.cells[addr(r, c)], rg = sumRange(cell?.v); if (!cell || !rg || !SUB_RE.test(cell.v)) continue;
    let [a, b] = rg;
    if (o.below) while (b + 1 < r && fresh.has(b + 1)) b++; else while (a - 1 > r && fresh.has(a - 1)) a--;
    if (a === rg[0] && b === rg[1]) continue;
    const col = colName(c); s.cells[addr(r, c)] = { ...cell, v: cell.v.replace(/\$?[A-Z]{1,3}\$?\d+\s*:\s*\$?[A-Z]{1,3}\$?\d+/i, `${col}${a + 1}:${col}${b + 1}`) };
  }
  for (const ins of plan.inserts) {
    const lab = addr(ins.at, o.by);
    s.cells[lab] = { ...(s.cells[lab] ?? {}), v: ins.kind === 'grand' ? fn.grand : `${fn.name} ${ins.key}`.trim(), s: { ...(s.cells[lab]?.s ?? {}), b: true } };
    for (const c of o.cols) {
      if (c === o.by) continue;
      const a = addr(ins.at, c), col = colName(c);
      s.cells[a] = { ...(s.cells[a] ?? {}), v: `=SUBTOTAL(${o.code},${col}${ins.d0 + 1}:${col}${ins.d1 + 1})`, s: { ...(s.cells[a]?.s ?? {}), b: true } };
      delete s.cells[a].cv;
    }
    // các ô khác của hàng tổng để trống (hàng chèn mới chỉ kế thừa định dạng)
  }
  if (plan.breaks.length) {
    const rows = new Set([...(s.breaks?.rows ?? []), ...plan.breaks]);
    s.breaks = { rows: Array.from(rows).sort((a, b) => a - b), cols: s.breaks?.cols ?? [] };
  }
  applyListOutline(s, { ...x, r1: plan.r1 }, !o.below);
}

/** Dựng lại phân cấp của danh sách từ các hàng tổng; nhóm ngoài danh sách giữ nguyên */
export function applyListOutline(s: SheetData, x: Rect, above: boolean) {
  const keep = (s.groups ?? []).filter((g) => g.r1 < x.r0 || g.r0 > x.r1 + 1);
  const mine = outlineFromFormulas(s, above, [x.r0, x.r1]).filter((g) => g.r0 >= x.r0 && g.r1 <= x.r1);
  const all = [...keep, ...mine];
  if (all.length) s.groups = all; else delete s.groups;
  if (above) s.olAbove = true; else delete s.olAbove;
}

/** Xóa tất cả: bỏ ngắt trang và phân cấp trong danh sách (các hàng tổng được xóa riêng bằng lệnh xóa hàng) */
export function clearListOutline(s: SheetData, x: Rect) {
  const keep = (s.groups ?? []).filter((g) => g.r1 < x.r0 || g.r0 > x.r1 + 1);
  if (keep.length) s.groups = keep; else delete s.groups;
  if (s.breaks?.rows.some((r) => r > x.r0 && r <= x.r1 + 1)) s.breaks = { ...s.breaks, rows: s.breaks.rows.filter((r) => r <= x.r0 || r > x.r1 + 1) };
}
