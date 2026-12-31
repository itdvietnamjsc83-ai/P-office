/* Phân cấp (Outline) nhiều mức như Excel: mỗi hàng có một mức (0–7), nhóm = dải hàng liền nhau cùng mức ≥ L.
 * Mô hình lưu là danh sách nhóm lồng nhau Outline[] (nhóm ngoài đứng trước nhóm trong khi trùng dải);
 * mức của nhóm = 1 + số nhóm chứa nó. Nút thu gọn nằm ở hàng tổng ngay dưới nhóm (hoặc ngay trên khi above). */
import type { Outline, SheetData } from './model';

export const MAX_OL = 7;

/** Mức phân cấp từng hàng (chỉ hàng có mức > 0) */
export function toLevels(groups: Outline[] | undefined): Map<number, number> {
  const m = new Map<number, number>();
  for (const g of groups ?? []) for (let r = g.r0; r <= g.r1; r++) m.set(r, (m.get(r) ?? 0) + 1);
  return m;
}

/** Dựng lại các nhóm từ mức từng hàng; giữ trạng thái thu gọn của nhóm cũ cùng dải và cùng mức */
export function fromLevels(levels: Map<number, number>, keep?: Outline[] | ((g: Outline, lvl: number) => boolean | undefined)): Outline[] {
  const rows = Array.from(levels.entries()).filter(([, l]) => l > 0).sort((a, b) => a[0] - b[0]);
  if (!rows.length) return [];
  const old = Array.isArray(keep) ? new Map(withLevels(keep).map(({ g, lvl }) => [`${lvl}:${g.r0}:${g.r1}`, !!g.collapsed])) : null;
  const maxL = Math.min(MAX_OL + 1, Math.max(...rows.map(([, l]) => l)));
  const out: { g: Outline; lvl: number }[] = [];
  for (let L = 1; L <= maxL; L++) {
    let cur: Outline | null = null;
    for (const [r, l] of rows) {
      if (l >= L) { if (cur && cur.r1 === r - 1) cur.r1 = r; else { cur = { r0: r, r1: r }; out.push({ g: cur, lvl: L }); } }
      else cur = null;
    }
  }
  for (const x of out) {
    const c = old ? old.get(`${x.lvl}:${x.g.r0}:${x.g.r1}`) : typeof keep === 'function' ? keep(x.g, x.lvl) : undefined;
    if (c) x.g.collapsed = true;
  }
  // nhóm ngoài trước, cùng mức theo thứ tự hàng
  return out.sort((a, b) => a.lvl - b.lvl || a.g.r0 - b.g.r0).map((x) => x.g);
}

/** Mỗi nhóm kèm mức của nó (1 = ngoài cùng) */
export function withLevels(groups: Outline[] | undefined): { g: Outline; lvl: number; i: number }[] {
  const gs = groups ?? [];
  const out = gs.map((g, i) => ({ g, i, lvl: 1 }));
  // nhóm chứa nhóm khác luôn đứng trước theo (hàng đầu tăng, hàng cuối giảm, thứ tự); chỉ giữ các nhóm còn phủ tới hàng đang xét
  let open: Outline[] = [];
  for (const x of out.slice().sort((a, b) => a.g.r0 - b.g.r0 || b.g.r1 - a.g.r1 || a.i - b.i)) {
    open = open.filter((o) => o.r1 >= x.g.r0);
    x.lvl += open.filter((o) => o.r1 >= x.g.r1).length;
    open.push(x.g);
  }
  return out;
}

export const maxLevel = (groups: Outline[] | undefined) => withLevels(groups).reduce((m, x) => Math.max(m, x.lvl), 0);

/** Hàng bị ẩn vì nằm trong nhóm đang thu gọn */
export function collapsedRows(groups: Outline[] | undefined): Set<number> {
  const set = new Set<number>();
  for (const g of groups ?? []) if (g.collapsed) for (let r = g.r0; r <= g.r1; r++) set.add(r);
  return set;
}

/** Nhóm: tăng mức các hàng r0..r1 lên 1 (tối đa 7) như lệnh Nhóm của Excel */
export function groupAdd(groups: Outline[] | undefined, r0: number, r1: number): Outline[] {
  const lv = toLevels(groups);
  for (let r = r0; r <= r1; r++) lv.set(r, Math.min(MAX_OL, (lv.get(r) ?? 0) + 1));
  return fromLevels(lv, groups ?? []);
}

/** Bỏ nhóm: giảm mức các hàng r0..r1 đi 1; trả về null nếu các hàng không thuộc nhóm nào */
export function groupRemove(groups: Outline[] | undefined, r0: number, r1: number): Outline[] | null {
  const lv = toLevels(groups);
  let hit = false;
  for (let r = r0; r <= r1; r++) { const l = lv.get(r) ?? 0; if (l > 0) { hit = true; if (l === 1) lv.delete(r); else lv.set(r, l - 1); } }
  if (!hit) return null;
  return fromLevels(lv, groups ?? []);
}

/** Nút mức 1, 2, 3… ở góc: hiện các hàng có mức < n (nhóm mức ≥ n thu gọn, nhóm mức < n mở) */
export function showLevel(groups: Outline[] | undefined, n: number): Outline[] {
  return withLevels(groups).map(({ g, lvl }) => ({ ...g, collapsed: lvl >= n ? true : undefined }));
}

/** Hàng tổng (nơi đặt nút +/−) của nhóm */
export const summaryRow = (g: Outline, above?: boolean) => (above ? g.r0 - 1 : g.r1 + 1);

/* ---------- phân cấp cột: thu gọn = độ rộng 0, độ rộng cũ nhớ trong nhóm (saved, -1 = độ rộng mặc định) ---------- */
/** Đặt lại danh sách nhóm cột: cột vừa bị thu gọn thì nhớ độ rộng rồi ẩn, cột hết bị thu gọn thì trả độ rộng cũ */
export function setColGroups(s: SheetData, groups: Outline[]) {
  const was = collapsedRows(s.colGroups), now = collapsedRows(groups), mem: Record<number, number> = Object.assign({}, ...(s.colGroups ?? []).map((g) => g.saved ?? {})), w = { ...(s.colW ?? {}) };
  was.forEach((c) => { if (now.has(c)) return; const v = mem[c]; if (v === undefined || v <= 0) delete w[c]; else w[c] = v; delete mem[c]; });
  now.forEach((c) => { if (!was.has(c)) mem[c] = w[c] ?? -1; w[c] = 0; });
  s.colGroups = groups.map(({ saved: _s, ...g }) => { const own: Record<number, number> = {}; let n = 0; if (g.collapsed) for (let c = g.r0; c <= g.r1; c++) if (mem[c] !== undefined) { own[c] = mem[c]; n++; } return n ? { ...g, saved: own } : g; });
  if (!s.colGroups.length) delete s.colGroups; if (Object.keys(w).length) s.colW = w; else delete s.colW;
}
