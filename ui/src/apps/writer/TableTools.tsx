import { useEffect, useRef, useState } from 'react';

/* =====================================================================
   Thao tác bảng bằng chuột như Word:
   - nút chọn cả bảng ở góc trên trái, ô kéo giãn ở góc dưới phải
   - dấu + ở đầu đường kẻ cột/hàng để chèn nhanh
   - mép trên cột (mũi tên chỉ xuống) chọn cả cột, mép trái hàng chọn cả hàng
   - kéo đường kẻ cột để đổi độ rộng
   ===================================================================== */

/* ---------- tiện ích bảng (lưới logic có tính colSpan) ---------- */
export const rowsOf = (t: HTMLTableElement) => Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap')); // bỏ hàng khoảng sang trang (chia trang)
export function colIndex(cell: HTMLTableCellElement) {
  let i = 0;
  let c = cell.previousElementSibling as HTMLTableCellElement | null;
  while (c) { i += c.colSpan || 1; c = c.previousElementSibling as HTMLTableCellElement | null; }
  return i;
}
export function cellAt(row: HTMLTableRowElement, col: number): HTMLTableCellElement | null {
  let i = 0;
  for (const c of Array.from(row.cells)) {
    if (col >= i && col < i + (c.colSpan || 1)) return c;
    i += c.colSpan || 1;
  }
  return null;
}
export const colCount = (t: HTMLTableElement) => Math.max(...rowsOf(t).map((r) => Array.from(r.cells).reduce((a, c) => a + (c.colSpan || 1), 0)));

export function clearCellSel(root: ParentNode = document) {
  root.querySelectorAll('.tsel').forEach((c) => c.classList.remove('tsel'));
}
export function selectedCells(t?: HTMLTableElement | null): HTMLTableCellElement[] {
  return Array.from((t ?? document).querySelectorAll<HTMLTableCellElement>('td.tsel, th.tsel'));
}
export function markCells(cells: HTMLTableCellElement[]) {
  clearCellSel();
  cells.forEach((c) => c.classList.add('tsel'));
  // đặt con trỏ vào ô đầu để các lệnh Bố cục bảng biết bảng nào
  if (cells[0]) {
    (cells[0].closest('.ed') as HTMLElement | null)?.focus({ preventScroll: true });
    const r = document.createRange();
    r.selectNodeContents(cells[0]);
    r.collapse(true);
    const s = window.getSelection()!;
    s.removeAllRanges();
    s.addRange(r);
  }
}
export const selectRow = (t: HTMLTableElement, r0: number, r1 = r0) =>
  markCells(rowsOf(t).slice(Math.min(r0, r1), Math.max(r0, r1) + 1).flatMap((r) => Array.from(r.cells)));
export const selectCol = (t: HTMLTableElement, c0: number, c1 = c0) =>
  markCells(rowsOf(t).flatMap((r) => {
    const out: HTMLTableCellElement[] = [];
    for (let c = Math.min(c0, c1); c <= Math.max(c0, c1); c++) { const x = cellAt(r, c); if (x && !out.includes(x)) out.push(x); }
    return out;
  }));
export const selectTable = (t: HTMLTableElement) => markCells(rowsOf(t).flatMap((r) => Array.from(r.cells)));

/* ---------- viền ô (menu Viền như Word: dưới/trên/trái/phải/tất cả/ngoài/trong/chéo) ---------- */
export type CellBorderKind = 't' | 'b' | 'l' | 'r' | 'none' | 'all' | 'outside' | 'inside' | 'h' | 'v' | 'd' | 'u';
type Side = 'top' | 'bottom' | 'left' | 'right';
const OPP: Record<Side, Side> = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' };
/** lưới logic của bảng có tính cả colSpan và rowSpan: grid[r][c] = ô phủ vị trí đó */
export function gridOf(t: HTMLTableElement) {
  const grid: HTMLTableCellElement[][] = [];
  const pos = new Map<HTMLTableCellElement, { r0: number; r1: number; c0: number; c1: number }>();
  rowsOf(t).forEach((row, r) => {
    grid[r] ??= [];
    let c = 0;
    for (const cell of Array.from(row.cells)) {
      while (grid[r][c]) c++;
      const b = { r0: r, r1: r + (cell.rowSpan || 1) - 1, c0: c, c1: c + (cell.colSpan || 1) - 1 };
      pos.set(cell, b);
      for (let rr = b.r0; rr <= b.r1; rr++) for (let cc = b.c0; cc <= b.c1; cc++) (grid[rr] ??= [])[cc] = cell;
      c = b.c1 + 1;
    }
  });
  return { grid, pos };
}
const sideOn = (c: HTMLTableCellElement, sd: Side) => {
  const st = getComputedStyle(c);
  return st.getPropertyValue(`border-${sd}-style`) !== 'none' && parseFloat(st.getPropertyValue(`border-${sd}-width`)) > 0;
};
/** Đặt viền cho vùng ô đã chọn như Word. Bấm lại lệnh khi các cạnh đã có viền → bỏ viền (bật/tắt).
    Bỏ viền một cạnh thì bỏ luôn cạnh đối diện của ô kề bên (bảng gộp viền: nét liền của ô kề vẫn hiện). */
export function setCellBorders(cells: HTMLTableCellElement[], kind: CellBorderKind, line = '1px solid #000000') {
  if (!cells.length) return;
  if (kind === 'd' || kind === 'u') {
    const v = kind === 'd' ? 'down' : 'up';
    const all = cells.every((c) => c.dataset.diag === v);
    cells.forEach((c) => (all ? delete c.dataset.diag : (c.dataset.diag = v)));
    return;
  }
  const t = cells[0].closest('table') as HTMLTableElement;
  const { grid, pos } = gridOf(t);
  const bx = cells.map((c) => pos.get(c)!).filter(Boolean);
  const R0 = Math.min(...bx.map((b) => b.r0)), R1 = Math.max(...bx.map((b) => b.r1));
  const C0 = Math.min(...bx.map((b) => b.c0)), C1 = Math.max(...bx.map((b) => b.c1));
  const targets: [HTMLTableCellElement, Side][] = [];
  cells.forEach((c) => {
    const b = pos.get(c); if (!b) return;
    const outer: Record<Side, boolean> = { top: b.r0 === R0, bottom: b.r1 === R1, left: b.c0 === C0, right: b.c1 === C1 };
    for (const sd of ['top', 'bottom', 'left', 'right'] as Side[]) {
      const o = outer[sd], horiz = sd === 'top' || sd === 'bottom';
      const want = kind === 'all' || kind === 'none' ? true : kind === 'outside' ? o : kind === 'inside' ? !o
        : kind === 'h' ? !o && horiz : kind === 'v' ? !o && !horiz : o && sd === ({ t: 'top', b: 'bottom', l: 'left', r: 'right' } as const)[kind];
      if (want) targets.push([c, sd]);
    }
  });
  if (!targets.length) return;
  const on = kind !== 'none' && !targets.every(([c, sd]) => sideOn(c, sd));
  /** ô kề bên phía cạnh sd của ô c */
  const neighbours = (c: HTMLTableCellElement, sd: Side) => {
    const b = pos.get(c)!; const out = new Set<HTMLTableCellElement>();
    if (sd === 'top' || sd === 'bottom') { const r = sd === 'top' ? b.r0 - 1 : b.r1 + 1; for (let cc = b.c0; cc <= b.c1; cc++) { const n = grid[r]?.[cc]; if (n && n !== c) out.add(n); } }
    else { const cc = sd === 'left' ? b.c0 - 1 : b.c1 + 1; for (let r = b.r0; r <= b.r1; r++) { const n = grid[r]?.[cc]; if (n && n !== c) out.add(n); } }
    return out;
  };
  for (const [c, sd] of targets) {
    c.style.setProperty(`border-${sd}`, on ? line : 'none');
    if (!on) neighbours(c, sd).forEach((n) => n.style.setProperty(`border-${OPP[sd]}`, 'none'));
  }
}

const newCell = (tag: string) => { const n = document.createElement(tag); n.innerHTML = '<br>'; return n; };
/** Ô mới mang định dạng của ô mẫu (nền, viền, căn, kiểu đoạn) nhưng không chép chữ – như Word khi chèn hàng/cột */
const cellLike = (src: HTMLTableCellElement | null | undefined, tag: string) => {
  const n = document.createElement(tag);
  if (src) {
    const st = src.getAttribute('style'); if (st) n.setAttribute('style', st);
    const cls = src.className.replace(/\btsel\b/g, '').trim(); if (cls) n.className = cls;
    const p0 = src.querySelector('p, h1, h2, h3, h4, h5, h6');
    if (p0) { const np = document.createElement(p0.tagName.toLowerCase()); const ps = p0.getAttribute('style'); if (ps) np.setAttribute('style', ps); if (p0.className) np.className = p0.className; np.innerHTML = '<br>'; n.appendChild(np); return n; }
  }
  n.innerHTML = '<br>';
  return n;
};
/** Chèn hàng trước hàng thứ at; from: hàng lấy định dạng (mặc định hàng ngay trên chỗ chèn, như Word) */
export function insertRowAt(t: HTMLTableElement, at: number, from?: number) {
  const rows = rowsOf(t);
  const ref = rows[Math.min(at, rows.length - 1)] ?? rows[0];
  const src = rows[Math.max(0, Math.min(rows.length - 1, from ?? (at > 0 ? at - 1 : 0)))];
  const n = colCount(t);
  const tr = document.createElement('tr');
  const srcStyle = src?.getAttribute('style'); if (srcStyle) tr.setAttribute('style', srcStyle);
  for (let i = 0; i < n; i++) { const sc = src ? cellAt(src, i) : null; tr.appendChild(cellLike(sc, 'td')); }
  if (at >= rows.length) ref.parentElement!.appendChild(tr);
  else ref.parentElement!.insertBefore(tr, ref);
  return tr;
}
/** Chèn cột trước cột thứ at; from: cột lấy định dạng (mặc định cột ngay bên trái chỗ chèn) */
export function insertColAt(t: HTMLTableElement, at: number, from?: number) {
  const fi = from ?? (at > 0 ? at - 1 : 0);
  rowsOf(t).forEach((r) => {
    const ref = cellAt(r, at);
    const tag = (ref ?? r.cells[r.cells.length - 1])?.tagName === 'TH' ? 'th' : 'td';
    const n = cellLike(cellAt(r, fi) ?? ref, tag);
    if (tag === 'th') { n.textContent = 'Cột mới'; }
    r.insertBefore(n, ref ?? null);
  });
  t.querySelector('colgroup')?.remove();
  t.style.tableLayout = '';
}
export function deleteRows(t: HTMLTableElement, idx: number[]) {
  const rows = rowsOf(t);
  [...new Set(idx)].sort((a, b) => b - a).forEach((i) => rows[i]?.remove());
  if (!t.rows.length) t.remove();
}
export function deleteCols(t: HTMLTableElement, idx: number[]) {
  const set = [...new Set(idx)].sort((a, b) => b - a);
  rowsOf(t).forEach((r) => set.forEach((c) => {
    const x = cellAt(r, c);
    if (!x) return;
    if ((x.colSpan || 1) > 1) x.colSpan -= 1;
    else x.remove();
  }));
  t.querySelector('colgroup')?.remove();
  if (!t.rows[0]?.cells.length) t.remove();
}
/** Gộp các ô đã chọn (cùng một hàng hoặc một khối chữ nhật) */
export function mergeCells(cells: HTMLTableCellElement[]): boolean {
  if (cells.length < 2) return false;
  const rows = [...new Set(cells.map((c) => (c.parentElement as HTMLTableRowElement).rowIndex))].sort((a, b) => a - b);
  const t = cells[0].closest('table')!;
  const first = cells[0];
  const html = cells.map((c) => c.innerHTML).filter((h) => h.replace(/<br>/g, '').trim()).join(' ');
  if (rows.length === 1) {
    first.colSpan = cells.reduce((a, c) => a + (c.colSpan || 1), 0);
  } else {
    const cols = [...new Set(cells.map(colIndex))];
    const top = cells.filter((c) => (c.parentElement as HTMLTableRowElement).rowIndex === rows[0]);
    first.colSpan = top.reduce((a, c) => a + (c.colSpan || 1), 0);
    first.rowSpan = rows.length;
    void cols;
  }
  first.innerHTML = html || '<br>';
  cells.slice(1).forEach((c) => c.remove());
  void t;
  return true;
}
export function splitCell(c: HTMLTableCellElement): boolean {
  const n = c.colSpan || 1;
  if (n < 2 && (c.rowSpan || 1) < 2) return false;
  c.rowSpan = 1;
  for (let i = 1; i < n; i++) c.after(newCell(c.tagName.toLowerCase()));
  c.colSpan = 1;
  return true;
}
export function distributeCols(t: HTMLTableElement) {
  const n = colCount(t);
  t.querySelector('colgroup')?.remove();
  const cg = document.createElement('colgroup');
  for (let i = 0; i < n; i++) { const c = document.createElement('col'); c.style.width = 100 / n + '%'; cg.appendChild(c); }
  t.prepend(cg);
  t.style.tableLayout = 'fixed';
  t.style.width = '100%';
}
export function autofit(t: HTMLTableElement) {
  t.querySelector('colgroup')?.remove();
  t.style.tableLayout = '';
  t.style.width = '';
}

/* ---------- kéo đường kẻ cột, cạnh bảng, đường kẻ hàng như Word ----------
   Word: kéo đường kẻ trong = đổi hai cột kề nhau (bảng giữ bề rộng), giữ Shift = chỉ đổi cột bên trái (bảng rộng/hẹp theo);
   kéo cạnh trái/phải = đổi cột đầu/cuối, bảng được tràn ra ngoài lề (tới mép giấy); kéo đường kẻ hàng = chiều cao tối thiểu của hàng. */
const MINW = 18; // px – cột hẹp nhất khi kéo
/** mép các cột (tọa độ màn hình) theo hàng có nhiều ô nhất */
export function colEdges(t: HTMLTableElement): number[] {
  const rows = rowsOf(t);
  const r = t.getBoundingClientRect();
  const ref = rows.reduce<HTMLTableRowElement | undefined>((a, b) => (!a || b.cells.length > a.cells.length ? b : a), undefined);
  if (!ref || !ref.cells.length) return [r.left, r.right];
  const xs = Array.from(ref.cells).map((c) => c.getBoundingClientRect().left);
  xs[0] = Math.min(xs[0], r.left);
  xs.push(r.right);
  return xs;
}
/** khung trang giấy chứa bảng – giới hạn kéo tràn lề */
const pageBox = (t: HTMLElement) => t.closest<HTMLElement>('.body-sec, .page')?.getBoundingClientRect();
/** độ cao phân trang thêm vào hàng (khoảng sang trang, đoạn bị đẩy) – để tính chiều cao thật của hàng */
const pageExtra = (row: HTMLTableRowElement) => Math.max(0, ...Array.from(row.cells).map((c) => {
  let s = 0;
  c.querySelectorAll<HTMLElement>('.pg-gap').forEach((g) => (s += g.getBoundingClientRect().height));
  c.querySelectorAll<HTMLElement>('[data-push]').forEach((b) => (s += Math.max(0, (parseFloat(b.style.marginTop) || 0) - (parseFloat(b.dataset.omt ?? '') || 0))));
  return s;
}));
export type ColDragInfo = { widths: number[]; i: number; dx: number };
/** Bắt đầu kéo mép cột i (0 = cạnh trái bảng, n = cạnh phải). Trả về hàm hủy. */
export function beginColDrag(t: HTMLTableElement, i: number, x0: number, zf: number, o: { shift?: boolean; onMove?: (d: ColDragInfo) => void; onEnd?: (changed: boolean) => void } = {}) {
  const xs = colEdges(t);
  const widths = xs.slice(1).map((x, k) => (x - xs[k]) / zf);
  const n = widths.length;
  const ml0 = parseFloat(getComputedStyle(t).marginLeft) || 0;
  const pb = pageBox(t), tr = t.getBoundingClientRect();
  const roomL = pb ? Math.max(0, (tr.left - pb.left) / zf) : 1e5;
  const roomR = pb ? Math.max(0, (pb.right - tr.right) / zf) : 1e5;
  let cols: HTMLElement[] | null = null;
  let changed = false;
  const freeze = () => {
    // cố định độ rộng cột bằng colgroup (như Word khi kéo: bảng chuyển sang độ rộng cố định)
    t.querySelector(':scope > colgroup')?.remove();
    const cg = document.createElement('colgroup');
    widths.forEach((w) => { const c = document.createElement('col'); c.style.width = w + 'px'; cg.appendChild(c); });
    t.prepend(cg);
    t.style.tableLayout = 'fixed';
    if (i === 0) { t.style.marginLeft = ml0 + 'px'; t.style.marginRight = ''; } // kéo cạnh trái: bảng thụt theo lề (bỏ căn giữa/phải)
    cols = Array.from(cg.children) as HTMLElement[];
    // viền ngoài (gộp viền) làm bảng rộng hơn tổng cột ~1px: trừ vào cột cuối để kéo nhiều lần bảng không nở dần
    const sum = widths.reduce((a, b) => a + b, 0);
    t.style.width = sum + 'px';
    const extra = t.getBoundingClientRect().width / zf - sum;
    if (Math.abs(extra) > 0.2 && Math.abs(extra) < 6 && widths[n - 1] - extra > MINW) { widths[n - 1] -= extra; cols[n - 1].style.width = widths[n - 1] + 'px'; t.style.width = sum - extra + 'px'; }
  };
  const mm = (ev: MouseEvent) => {
    ev.preventDefault();
    let dx = (ev.clientX - x0) / zf;
    if (!cols && Math.abs(dx) < 1) return;
    if (!cols) freeze();
    const w = widths.slice();
    if (i <= 0) { dx = Math.max(-roomL, Math.min(widths[0] - MINW, dx)); w[0] = widths[0] - dx; t.style.marginLeft = ml0 + dx + 'px'; }
    else if (i >= n) { dx = Math.max(MINW - widths[n - 1], Math.min(roomR, dx)); w[n - 1] = widths[n - 1] + dx; }
    else if (o.shift) { dx = Math.max(MINW - widths[i - 1], Math.min(roomR, dx)); w[i - 1] = widths[i - 1] + dx; }
    else { dx = Math.max(MINW - widths[i - 1], Math.min(widths[i] - MINW, dx)); w[i - 1] = widths[i - 1] + dx; w[i] = widths[i] - dx; }
    w.forEach((v, k) => (cols![k].style.width = Math.round(v * 100) / 100 + 'px'));
    t.style.width = Math.round(w.reduce((a, b) => a + b, 0) * 100) / 100 + 'px';
    changed = Math.abs(dx) >= 0.5;
    o.onMove?.({ widths: w, i, dx });
  };
  const up = () => { window.removeEventListener('mousemove', mm, true); window.removeEventListener('mouseup', up, true); o.onEnd?.(changed); };
  window.addEventListener('mousemove', mm, true);
  window.addEventListener('mouseup', up, true);
  return up;
}
/** kéo đường kẻ dưới của hàng: đặt chiều cao tối thiểu (Word: Chiều cao hàng – Ít nhất) */
export function beginRowDrag(row: HTMLTableRowElement, y0: number, zf: number, o: { onMove?: (h: number) => void; onEnd?: (changed: boolean) => void } = {}) {
  const h0 = (row.getBoundingClientRect().height - pageExtra(row)) / zf;
  let changed = false;
  const mm = (ev: MouseEvent) => {
    ev.preventDefault();
    const dy = (ev.clientY - y0) / zf;
    if (!changed && Math.abs(dy) < 1) return;
    changed = true;
    const h = Math.max(8, Math.round((h0 + dy) * 4) / 4);
    row.style.height = h + 'px';
    o.onMove?.(h);
  };
  const up = () => { window.removeEventListener('mousemove', mm, true); window.removeEventListener('mouseup', up, true); o.onEnd?.(changed); };
  window.addEventListener('mousemove', mm, true);
  window.addEventListener('mouseup', up, true);
}
/** kéo nút bốn mũi tên: dời bảng sang trái/phải (thụt bảng, được tràn lề tới mép giấy). Trả về true nếu có dời. */
export function beginTableMove(t: HTMLTableElement, x0: number, zf: number, o: { onEnd?: (moved: boolean) => void } = {}) {
  const ml0 = parseFloat(getComputedStyle(t).marginLeft) || 0;
  const pb = pageBox(t), tr = t.getBoundingClientRect();
  const roomL = pb ? Math.max(0, (tr.left - pb.left) / zf) : 1e5;
  const roomR = pb ? Math.max(0, (pb.right - tr.right) / zf) : 1e5;
  const st0 = { ml: t.style.marginLeft, mr: t.style.marginRight };
  let moved = false;
  const mm = (ev: MouseEvent) => {
    ev.preventDefault();
    const dx = Math.max(-roomL, Math.min(roomR, (ev.clientX - x0) / zf));
    if (!moved && Math.abs(ev.clientX - x0) < 3) return;
    moved = true;
    t.style.marginLeft = Math.round((ml0 + dx) * 100) / 100 + 'px';
    t.style.marginRight = '';
  };
  const up = () => {
    window.removeEventListener('mousemove', mm, true); window.removeEventListener('mouseup', up, true);
    if (!moved) { t.style.marginLeft = st0.ml; t.style.marginRight = st0.mr; }
    o.onEnd?.(moved);
  };
  window.addEventListener('mousemove', mm, true);
  window.addEventListener('mouseup', up, true);
}

/* ---------- lớp phủ tương tác ---------- */
type Geo = { el: HTMLTableElement; x: number; y: number; w: number; h: number; cols: number[]; rows: number[] };

export function TableTools(p: { host: HTMLElement | null; zoom: number; onChange: () => void; disabled?: boolean }) {
  const [g, setG] = useState<Geo | null>(null);
  const drag = useRef<null | { kind: 'col' | 'row' | 'move' | 'size'; i: number; startX: number; startY: number; widths: number[]; tw: number; th: number }>(null);
  const anchor = useRef<{ kind: 'row' | 'col'; i: number } | null>(null);

  const measure = (t: HTMLTableElement): Geo | null => {
    const host = p.host;
    if (!host) return null;
    const hr = host.getBoundingClientRect();
    const ox = hr.left - host.scrollLeft, oy = hr.top - host.scrollTop;
    const r = t.getBoundingClientRect();
    const ref = rowsOf(t).reduce((a, b) => (b.cells.length > a.cells.length ? b : a), t.rows[0]);
    if (!ref) return null;
    const cols = Array.from(ref.cells).map((c) => c.getBoundingClientRect().left - ox);
    cols.push(r.right - ox);
    const rows = rowsOf(t).map((row) => row.getBoundingClientRect().top - oy);
    rows.push(r.bottom - oy);
    return { el: t, x: r.left - ox, y: r.top - oy, w: r.width, h: r.height, cols, rows };
  };

  useEffect(() => {
    const host = p.host;
    if (!host || p.disabled) { setG(null); return; }
    let raf = 0;
    const move = (e: MouseEvent) => {
      if (drag.current) return;
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => {
        const tables = Array.from(host.querySelectorAll<HTMLTableElement>('.ed table'));
        const hit = tables.find((t) => {
          const r = t.getBoundingClientRect();
          return e.clientX >= r.left - 34 && e.clientX <= r.right + 16 && e.clientY >= r.top - 34 && e.clientY <= r.bottom + 16;
        });
        // xem nhiều trang: bảng vắt qua hai trang (nhiều mảnh) – công cụ theo khung bao không khớp chỗ nào → không hiện
        setG(hit && !(hit.closest('.mp-wrap.on') && hit.getClientRects().length > 1) ? measure(hit) : null);
      });
    };
    const leave = () => !drag.current && setG(null);
    host.addEventListener('mousemove', move);
    host.addEventListener('mouseleave', leave);
    return () => {
      host.removeEventListener('mousemove', move);
      host.removeEventListener('mouseleave', leave);
      cancelAnimationFrame(raf);
    };
  }, [p.host, p.disabled]);

  if (!g || !g.el.isConnected) return null;
  const refresh = () => {
    p.onChange();
    requestAnimationFrame(() => setG(g.el.isConnected ? measure(g.el) : null));
  };
  const zf = p.zoom / 100;

  const startColDrag = (i: number, e: React.MouseEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const t = g.el;
    drag.current = { kind: 'col', i, startX: e.clientX, startY: e.clientY, widths: [], tw: g.w / zf, th: g.h / zf };
    beginColDrag(t, i, e.clientX, zf, {
      shift: e.shiftKey,
      onMove: () => setG(measure(t)),
      onEnd: (ch) => { drag.current = null; if (ch) refresh(); else setG(measure(t)); },
    });
  };
  const startRowDrag = (k: number, e: React.MouseEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const t = g.el, row = rowsOf(t)[k];
    if (!row) return;
    drag.current = { kind: 'row', i: k, startX: e.clientX, startY: e.clientY, widths: [], tw: g.w / zf, th: g.h / zf };
    beginRowDrag(row, e.clientY, zf, {
      onMove: () => setG(measure(t)),
      onEnd: (ch) => { drag.current = null; if (ch) refresh(); else setG(measure(t)); },
    });
  };
  const startMove = (e: React.MouseEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const t = g.el;
    drag.current = { kind: 'move', i: 0, startX: e.clientX, startY: e.clientY, widths: [], tw: g.w / zf, th: g.h / zf };
    beginTableMove(t, e.clientX, zf, {
      onEnd: (moved) => { drag.current = null; if (moved) refresh(); else selectTable(t); },
    });
  };
  const startSizeDrag = (e: React.MouseEvent) => {
    e.preventDefault();
    const t = g.el;
    drag.current = { kind: 'size', i: 0, startX: e.clientX, startY: e.clientY, widths: [], tw: g.w / zf, th: g.h / zf };
    t.querySelector('colgroup')?.remove();
    t.style.tableLayout = '';
    const mm = (ev: MouseEvent) => {
      const d = drag.current!;
      t.style.width = Math.max(80, d.tw + (ev.clientX - d.startX) / zf) + 'px';
      const rows = rowsOf(t);
      const dh = (ev.clientY - d.startY) / zf / rows.length;
      if (Math.abs(dh) > 1) rows.forEach((r) => (r.style.height = Math.max(20, d.th / rows.length + dh) + 'px'));
      setG(measure(t));
    };
    const up = () => { drag.current = null; window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); refresh(); };
    window.addEventListener('mousemove', mm);
    window.addEventListener('mouseup', up);
  };
  /** Chọn cột/hàng như Word: bấm mép trên cột (mép trái hàng); kéo ngang/dọc để chọn nhiều; Shift để nối vùng.
      Tự giữ thao tác kéo để trình duyệt không kéo vùng chọn chữ lan ra cả bảng. */
  const pickLine = (kind: 'row' | 'col', i: number, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const right = e.button === 2;
    if (right && selectedCells(g.el).length) return; // chuột phải trên vùng đã chọn: giữ vùng chọn cho menu
    const a = e.shiftKey && anchor.current?.kind === kind ? anchor.current.i : i;
    if (!e.shiftKey) anchor.current = { kind, i };
    const pick = (b: number) => (kind === 'col' ? selectCol(g.el, a, b) : selectRow(g.el, a, b));
    pick(i);
    if (right) return;
    const t = g.el;
    const host = p.host!;
    const at = (ev: MouseEvent) => {
      const geo = measure(t);
      if (!geo) return i;
      const hr = host.getBoundingClientRect();
      const v = kind === 'col' ? ev.clientX - hr.left + host.scrollLeft : ev.clientY - hr.top + host.scrollTop;
      const edges = kind === 'col' ? geo.cols : geo.rows;
      let k = edges.findIndex((x, j) => j < edges.length - 1 && v >= x && v < edges[j + 1]);
      if (k < 0) k = v < edges[0] ? 0 : edges.length - 2;
      return k;
    };
    let last = i;
    const mm = (ev: MouseEvent) => { ev.preventDefault(); const k = at(ev); if (k !== last) { last = k; pick(k); } };
    const up = () => { window.removeEventListener('mousemove', mm, true); window.removeEventListener('mouseup', up, true); pick(last); };
    window.addEventListener('mousemove', mm, true);
    window.addEventListener('mouseup', up, true);
  };
  const plusSvg = <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true"><circle cx="8" cy="8" r="7.25" fill="#2563eb" stroke="#fff" strokeWidth="1.5" /><path d="M8 4.6v6.8M4.6 8h6.8" stroke="#fff" strokeWidth="1.8" strokeLinecap="round" /></svg>;

  return (
    <div className="tt-layer">
      <button className="tt-handle" style={{ left: g.x - 18, top: g.y - 18 }} title="Chọn cả bảng (kéo sang trái/phải để dời bảng)" onMouseDown={startMove}>
        {/* mũi tên bốn hướng vẽ cân giữa ô 15×15 */}
        <svg width="13" height="13" viewBox="0 0 13 13" aria-hidden="true">
          <path d="M6.5 2.2v8.6M2.2 6.5h8.6" stroke="currentColor" strokeWidth="1.1" />
          <path d="M6.5 0.6 4.6 2.9h3.8zM6.5 12.4 4.6 10.1h3.8zM0.6 6.5 2.9 4.6v3.8zM12.4 6.5 10.1 4.6v3.8z" fill="currentColor" />
        </svg>
      </button>
      <div className="tt-size" style={{ left: g.x + g.w + 2, top: g.y + g.h + 2 }} title="Kéo để đổi kích thước bảng" onMouseDown={startSizeDrag} />
      {/* chọn cột: mép trên mỗi cột (kéo ngang để chọn nhiều cột) */}
      {g.cols.slice(0, -1).map((x, i) => (
        <div key={'cs' + i} className="tt-colsel" style={{ left: x, top: g.y - 11, width: g.cols[i + 1] - x, height: 11 }} title="Chọn cột (kéo để chọn nhiều cột, Shift: nối vùng chọn)" onMouseDown={(e) => pickLine('col', i, e)} />
      ))}
      {/* chọn hàng: mép trái mỗi hàng (kéo dọc để chọn nhiều hàng) */}
      {g.rows.slice(0, -1).map((y, i) => (
        <div key={'rs' + i} className="tt-rowsel" style={{ left: g.x - 12, top: y, width: 11, height: g.rows[i + 1] - y }} title="Chọn hàng (kéo để chọn nhiều hàng, Shift: nối vùng chọn)" onMouseDown={(e) => pickLine('row', i, e)} />
      ))}
      {/* dấu + chèn cột: rê chuột lên đầu đường kẻ dọc (như Word) */}
      {g.cols.map((x, i) => (
        <div key={'pc' + i} className="tt-plus-wrap col" style={{ left: x - 8, top: g.y - 32, height: 32, ['--len' as string]: g.h + 16 + 'px' }}>
          <button className="tt-plus" title={i === g.cols.length - 1 ? 'Chèn cột vào cuối' : i === 0 ? 'Chèn cột vào đầu' : 'Chèn cột tại đây'} onMouseDown={(e) => e.preventDefault()} onClick={() => { insertColAt(g.el, i); refresh(); }}>{plusSvg}</button>
          <i className="tt-hot" />
        </div>
      ))}
      {/* dấu + chèn hàng: rê chuột vào đầu đường kẻ ngang */}
      {g.rows.map((y, i) => (
        <div key={'pr' + i} className="tt-plus-wrap row" style={{ left: g.x - 32, top: y - 8, width: 32, ['--len' as string]: g.w + 16 + 'px' }}>
          <button className="tt-plus" title={i === g.rows.length - 1 ? 'Chèn hàng vào cuối' : i === 0 ? 'Chèn hàng vào đầu' : 'Chèn hàng tại đây'} onMouseDown={(e) => e.preventDefault()} onClick={() => { insertRowAt(g.el, i); refresh(); }}>{plusSvg}</button>
          <i className="tt-hot" />
        </div>
      ))}
      {/* kéo đường kẻ hàng (chiều cao tối thiểu của hàng) */}
      {g.rows.slice(1).map((y, k) => (
        <div key={'rr' + k} className="tt-rowresize" style={{ left: g.x + 4, top: y - 3, width: Math.max(0, g.w - 8) }} title="Kéo để đổi chiều cao hàng" onMouseDown={(e) => startRowDrag(k, e)} />
      ))}
      {/* kéo đường kẻ cột và hai cạnh bảng (được tràn ra ngoài lề như Word; giữ Shift: chỉ đổi cột bên trái) */}
      {g.cols.map((x, k) => (
        <div key={'cr' + k} className={'tt-colresize' + (k === 0 ? ' edge-l' : k === g.cols.length - 1 ? ' edge-r' : '')} style={{ left: x - 3, top: g.y, height: g.h }} title={k === 0 ? 'Kéo cạnh trái bảng (được kéo ra ngoài lề)' : k === g.cols.length - 1 ? 'Kéo cạnh phải bảng (được kéo ra ngoài lề)' : 'Kéo để đổi độ rộng cột (Shift: chỉ đổi cột bên trái)'} onMouseDown={(e) => startColDrag(k, e)} />
      ))}
    </div>
  );
}
