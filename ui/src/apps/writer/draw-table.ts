/* L8 (P2): Vẽ bảng bằng bút và Tẩy như Word – thao tác trên lưới bảng (có gộp ô ngang/dọc):
   - kéo hình chữ nhật ngoài bảng → bảng 1 ô đúng kích thước;
   - kẻ đường ngang/dọc trong bảng → tách các ô mà đường đi qua (thêm hàng/cột lưới, ô khác giãn colspan/rowspan);
   - Tẩy: bấm lên đường kẻ giữa hai ô → gộp hai ô; lưới thừa được thu gọn. */

type Box = { r0: number; c0: number; r1: number; c1: number };
export type Grid = { rows: HTMLTableRowElement[]; at: (HTMLTableCellElement | null)[][]; box: Map<HTMLTableCellElement, Box>; nCols: number };

/** dựng lưới: mỗi ô lưới trỏ tới phần tử td/th đang phủ nó */
export function buildGrid(t: HTMLTableElement): Grid {
  const rows = Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap'));
  const at: (HTMLTableCellElement | null)[][] = rows.map(() => []);
  const box = new Map<HTMLTableCellElement, Box>();
  rows.forEach((tr, r) => {
    let c = 0;
    for (const cell of Array.from(tr.cells)) {
      while (at[r][c]) c++;
      const cs = Math.max(1, cell.colSpan || 1), rs = Math.max(1, cell.rowSpan || 1);
      for (let i = 0; i < rs && r + i < rows.length; i++) for (let j = 0; j < cs; j++) at[r + i][c + j] = cell;
      box.set(cell, { r0: r, c0: c, r1: Math.min(rows.length - 1, r + rs - 1), c1: c + cs - 1 });
      c += cs;
    }
  });
  const nCols = Math.max(0, ...at.map((row) => row.length));
  at.forEach((row) => { for (let c = 0; c < nCols; c++) row[c] ??= null; });
  return { rows, at, box, nCols };
}

const uniq = <T,>(xs: (T | null)[]) => [...new Set(xs.filter((x): x is T => !!x))];

/** ô mới giống ô mẫu (thẻ, kiểu viền/nền/căn), nội dung rỗng */
export function cloneCell(src: HTMLTableCellElement): HTMLTableCellElement {
  const n = document.createElement(src.tagName.toLowerCase() as 'td') as HTMLTableCellElement;
  const st = src.getAttribute('style'); if (st) n.setAttribute('style', st);
  n.style.removeProperty('width'); n.style.removeProperty('height');
  for (const a of ['data-hdr', 'data-diag']) { const v = src.getAttribute(a); if (v) n.setAttribute(a, v); }
  n.innerHTML = '<br>';
  return n;
}

/** đặt ô mới vào hàng tại cột lưới gc (trước ô đầu tiên bắt đầu sau gc) */
function placeInRow(g: Grid, tr: HTMLTableRowElement, gc: number, cell: HTMLTableCellElement) {
  const next = Array.from(tr.cells).find((x) => (g.box.get(x)?.c0 ?? Infinity) > gc);
  tr.insertBefore(cell, next ?? null);
}

/** độ rộng cột lưới (px, chưa thu phóng) đo từ cạnh các ô */
export function gridEdges(g: Grid, axis: 'x' | 'y'): number[] {
  const n = axis === 'x' ? g.nCols : g.rows.length;
  const E: (number | undefined)[] = Array.from({ length: n + 1 }, () => undefined);
  g.box.forEach((b, cell) => {
    const r = cell.getBoundingClientRect();
    if (axis === 'x') { E[b.c0] ??= r.left; E[b.c1 + 1] ??= r.right; } else { E[b.r0] ??= r.top; E[b.r1 + 1] ??= r.bottom; }
  });
  if (axis === 'y') g.rows.forEach((tr, i) => { const r = tr.getBoundingClientRect(); E[i] ??= r.top; E[i + 1] ??= r.bottom; });
  // nội suy chỗ thiếu
  for (let i = 0; i <= n; i++) if (E[i] === undefined) { let a = i - 1; while (a >= 0 && E[a] === undefined) a--; let b = i + 1; while (b <= n && E[b] === undefined) b++; const va = a >= 0 ? E[a]! : 0, vb = b <= n ? E[b]! : va; E[i] = va + ((vb - va) * (i - a)) / Math.max(1, b - a); }
  return E as number[];
}

const SNAP = 4;
/** cố định độ rộng cột bằng colgroup (px theo tài liệu) */
function setCols(t: HTMLTableElement, widths: number[]) {
  t.querySelector(':scope > colgroup')?.remove();
  const cg = document.createElement('colgroup');
  widths.forEach((w) => { const c = document.createElement('col'); c.style.width = Math.max(8, Math.round(w)) + 'px'; cg.appendChild(c); });
  t.prepend(cg);
  t.style.tableLayout = 'fixed';
  t.style.width = Math.round(widths.reduce((a, b) => a + b, 0)) + 'px';
}

/** Kẻ đường dọc tại x (tọa độ màn hình) từ y0 đến y1: tách các ô đường đi qua. zf = hệ số thu phóng. Trả về true nếu bảng đổi. */
export function splitAtX(t: HTMLTableElement, x: number, y0: number, y1: number, zf: number): boolean {
  const g = buildGrid(t); if (!g.nCols) return false;
  const E = gridEdges(g, 'x');
  const lo = Math.min(y0, y1), hi = Math.max(y0, y1);
  const crossed = (cell: HTMLTableCellElement) => { const r = cell.getBoundingClientRect(); const ov = Math.min(hi, r.bottom) - Math.max(lo, r.top); return ov >= Math.min(10, r.height * 0.5); };
  // trùng một đường lưới có sẵn: chỉ tách các ô (gộp) vắt ngang đường đó
  const k = E.findIndex((e) => Math.abs(e - x) <= SNAP);
  if (k > 0 && k < g.nCols) {
    let changed = false;
    for (const cell of uniq(g.at.flatMap((row) => [row[k - 1], row[k]]))) {
      const b = g.box.get(cell)!; if (!(b.c0 < k && b.c1 >= k) || !crossed(cell)) continue;
      const nc = cloneCell(cell); nc.colSpan = b.c1 - k + 1; nc.rowSpan = cell.rowSpan; cell.colSpan = k - b.c0; cell.after(nc); changed = true;
    }
    return changed;
  }
  if (k === 0 || k === g.nCols) return false;
  const gc = E.findIndex((e, i) => i < g.nCols && e < x && x < E[i + 1]);
  if (gc < 0) return false;
  const targets = uniq(g.at.map((row) => row[gc]));
  if (!targets.some(crossed)) return false;
  for (const cell of targets) {
    const b = g.box.get(cell)!;
    if (!crossed(cell)) { cell.colSpan = (cell.colSpan || 1) + 1; continue; }
    const nc = cloneCell(cell); nc.colSpan = b.c1 - gc + 1; nc.rowSpan = cell.rowSpan || 1;
    cell.colSpan = gc - b.c0 + 1; cell.after(nc);
  }
  const widths = E.slice(1).map((e, i) => (e - E[i]) / zf);
  widths.splice(gc, 1, (x - E[gc]) / zf, (E[gc + 1] - x) / zf);
  setCols(t, widths);
  return true;
}

/** Kẻ đường ngang tại y từ x0 đến x1: tách các ô đường đi qua (thêm hàng lưới; ô không bị cắt giãn rowspan). */
export function splitAtY(t: HTMLTableElement, y: number, x0: number, x1: number, zf: number): boolean {
  const g = buildGrid(t); if (!g.rows.length) return false;
  const E = gridEdges(g, 'y');
  const lo = Math.min(x0, x1), hi = Math.max(x0, x1);
  const crossed = (cell: HTMLTableCellElement) => { const r = cell.getBoundingClientRect(); const ov = Math.min(hi, r.right) - Math.max(lo, r.left); return ov >= Math.min(10, r.width * 0.5); };
  const k = E.findIndex((e) => Math.abs(e - y) <= SNAP);
  if (k > 0 && k < g.rows.length) {
    let changed = false;
    for (const cell of uniq(g.at[k - 1].concat(g.at[k]))) {
      const b = g.box.get(cell)!; if (!(b.r0 < k && b.r1 >= k) || !crossed(cell)) continue;
      const nc = cloneCell(cell); nc.rowSpan = b.r1 - k + 1; nc.colSpan = cell.colSpan || 1; cell.rowSpan = k - b.r0;
      placeInRow(g, g.rows[k], b.c0, nc); changed = true;
    }
    return changed;
  }
  if (k === 0 || k === g.rows.length) return false;
  const gr = E.findIndex((e, i) => i < g.rows.length && e < y && y < E[i + 1]);
  if (gr < 0) return false;
  const targets = uniq(g.at[gr]);
  if (!targets.some(crossed)) return false;
  const src = g.rows[gr];
  const ntr = document.createElement('tr');
  const st = src.getAttribute('style'); if (st) ntr.setAttribute('style', st);
  src.after(ntr);
  const top = (y - E[gr]) / zf, bottom = (E[gr + 1] - y) / zf;
  for (const cell of targets) {
    const b = g.box.get(cell)!;
    if (!crossed(cell)) { cell.rowSpan = (cell.rowSpan || 1) + 1; continue; }
    const nc = cloneCell(cell); nc.colSpan = cell.colSpan || 1; nc.rowSpan = b.r1 - gr + 1;
    cell.rowSpan = gr - b.r0 + 1;
    ntr.appendChild(nc); // targets theo thứ tự cột → nối đúng thứ tự
    if (b.r1 === gr) { cell.style.height = Math.max(12, Math.round(top)) + 'px'; nc.style.height = Math.max(12, Math.round(bottom)) + 'px'; }
  }
  return true;
}

/** Tẩy: bấm gần đường kẻ giữa hai ô (x, y màn hình) → gộp hai ô nếu ghép thành hình chữ nhật. Trả về thông báo lỗi hoặc true. */
export function eraseAt(t: HTMLTableElement, x: number, y: number): boolean | string {
  const g = buildGrid(t);
  const cells = [...g.box.keys()];
  const hit = (cx: number, cy: number) => cells.find((c) => { const r = c.getBoundingClientRect(); return cx >= r.left && cx <= r.right && cy >= r.top && cy <= r.bottom; });
  const here = hit(x, y); if (!here) return false;
  const r = here.getBoundingClientRect();
  const d = [['l', x - r.left], ['r', r.right - x], ['t', y - r.top], ['b', r.bottom - y]] as const;
  const [side, dist] = [...d].sort((a, b) => a[1] - b[1])[0];
  if (dist > 6) return false;
  const other = side === 'l' ? hit(r.left - 6, y) : side === 'r' ? hit(r.right + 6, y) : side === 't' ? hit(x, r.top - 6) : hit(x, r.bottom + 6);
  if (!other || other === here) return 'Đây là đường viền ngoài của bảng – không có ô nào để gộp.';
  const a = g.box.get(here)!, b = g.box.get(other)!;
  const [A, B, ba, bb] = (side === 'l' || side === 't') ? [other, here, b, a] : [here, other, a, b];
  const horiz = side === 'l' || side === 'r';
  if (horiz ? !(ba.r0 === bb.r0 && ba.r1 === bb.r1) : !(ba.c0 === bb.c0 && ba.c1 === bb.c1)) return 'Không thể gộp hai ô này vì chúng không tạo thành hình chữ nhật.';
  const keep = (c: HTMLTableCellElement) => c.innerHTML.replace(/<br\s*\/?>/g, '').trim();
  if (keep(B)) A.innerHTML = keep(A) ? A.innerHTML + B.innerHTML : B.innerHTML;
  if (horiz) A.colSpan = (A.colSpan || 1) + (B.colSpan || 1); else A.rowSpan = (A.rowSpan || 1) + (B.rowSpan || 1);
  B.remove();
  normalize(t);
  return true;
}

/** thu gọn lưới: bỏ hàng rỗng (mọi ô đều do rowspan phủ xuống) và đường cột không còn ô nào bắt đầu */
export function normalize(t: HTMLTableElement) {
  // hàng không còn ô riêng
  for (let guard = 0; guard < 50; guard++) {
    const g = buildGrid(t);
    const ri = g.rows.findIndex((tr) => !tr.cells.length);
    if (ri < 0) break;
    uniq(g.at[ri]).forEach((c) => { if ((c.rowSpan || 1) > 1) c.rowSpan -= 1; });
    g.rows[ri].remove();
  }
  // đường cột lưới không còn ô nào bắt đầu tại đó → gộp hai cột lưới
  for (let guard = 0; guard < 50; guard++) {
    const g = buildGrid(t);
    let k = -1;
    for (let c = 1; c < g.nCols; c++) if (![...g.box.values()].some((b) => b.c0 === c)) { k = c; break; }
    if (k < 0) break;
    uniq(g.at.map((row) => row[k])).forEach((c) => { if ((c.colSpan || 1) > 1) c.colSpan -= 1; });
    const cols = t.querySelectorAll(':scope > colgroup > col');
    if (cols.length === g.nCols) { const a = cols[k - 1] as HTMLElement, b = cols[k] as HTMLElement; const w = (parseFloat(a.style.width) || 0) + (parseFloat(b.style.width) || 0); if (w) a.style.width = w + 'px'; b.remove(); }
  }
}

/** bảng 1 ô vẽ bằng bút: rộng w, cao h (px tài liệu), viền đen mảnh như Word */
export function newDrawnTable(w: number, h: number): HTMLTableElement {
  const t = document.createElement('table');
  t.className = 'tbl';
  const td = document.createElement('td');
  td.style.border = '1px solid #000000';
  td.style.height = Math.max(16, Math.round(h)) + 'px';
  td.innerHTML = '<br>';
  const tr = document.createElement('tr'); tr.appendChild(td);
  const tb = document.createElement('tbody'); tb.appendChild(tr); t.appendChild(tb);
  setCols(t, [Math.max(24, w)]);
  return t;
}
