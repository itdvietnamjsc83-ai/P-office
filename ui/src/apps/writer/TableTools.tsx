import { useEffect, useRef, useState } from 'react';
import { Move, Plus } from 'lucide-react';

/* =====================================================================
   Thao tác bảng bằng chuột như Word:
   - nút chọn cả bảng ở góc trên trái, ô kéo giãn ở góc dưới phải
   - dấu + ở đầu đường kẻ cột/hàng để chèn nhanh
   - mép trên cột (mũi tên chỉ xuống) chọn cả cột, mép trái hàng chọn cả hàng
   - kéo đường kẻ cột để đổi độ rộng
   ===================================================================== */

/* ---------- tiện ích bảng (lưới logic có tính colSpan) ---------- */
export const rowsOf = (t: HTMLTableElement) => Array.from(t.rows);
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

const newCell = (tag: string) => { const n = document.createElement(tag); n.innerHTML = '<br>'; return n; };
export function insertRowAt(t: HTMLTableElement, at: number) {
  const rows = rowsOf(t);
  const ref = rows[Math.min(at, rows.length - 1)] ?? rows[0];
  const n = colCount(t);
  const tr = document.createElement('tr');
  for (let i = 0; i < n; i++) tr.appendChild(newCell('td'));
  if (at >= rows.length) ref.parentElement!.appendChild(tr);
  else ref.parentElement!.insertBefore(tr, ref);
  return tr;
}
export function insertColAt(t: HTMLTableElement, at: number) {
  rowsOf(t).forEach((r) => {
    const ref = cellAt(r, at);
    const tag = (ref ?? r.cells[r.cells.length - 1])?.tagName === 'TH' ? 'th' : 'td';
    const n = newCell(tag);
    if (tag === 'th') n.textContent = 'Cột mới';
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

/* ---------- lớp phủ tương tác ---------- */
type Geo = { el: HTMLTableElement; x: number; y: number; w: number; h: number; cols: number[]; rows: number[] };

export function TableTools(p: { host: HTMLElement | null; zoom: number; onChange: () => void; disabled?: boolean }) {
  const [g, setG] = useState<Geo | null>(null);
  const drag = useRef<null | { kind: 'col' | 'size'; i: number; startX: number; startY: number; widths: number[]; tw: number; th: number }>(null);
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
        setG(hit ? measure(hit) : null);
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
    e.preventDefault();
    e.stopPropagation();
    const widths = g.cols.slice(1).map((x, k) => (x - g.cols[k]) / zf);
    drag.current = { kind: 'col', i, startX: e.clientX, startY: e.clientY, widths, tw: g.w / zf, th: g.h / zf };
    const t = g.el;
    // cố định độ rộng cột bằng colgroup
    t.querySelector('colgroup')?.remove();
    const cg = document.createElement('colgroup');
    widths.forEach((w) => { const c = document.createElement('col'); c.style.width = w + 'px'; cg.appendChild(c); });
    t.prepend(cg);
    t.style.tableLayout = 'fixed';
    t.style.width = widths.reduce((a, b) => a + b, 0) + 'px';
    const mm = (ev: MouseEvent) => {
      const d = drag.current!;
      const dx = (ev.clientX - d.startX) / zf;
      const a = Math.max(24, d.widths[i - 1] + dx);
      const b = Math.max(24, d.widths[i] - (a - d.widths[i - 1]));
      const cs = cg.querySelectorAll('col');
      (cs[i - 1] as HTMLElement).style.width = a + 'px';
      (cs[i] as HTMLElement).style.width = b + 'px';
      setG(measure(t));
    };
    const up = () => { drag.current = null; window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); refresh(); };
    window.addEventListener('mousemove', mm);
    window.addEventListener('mouseup', up);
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
  const pickCol = (i: number, e: React.MouseEvent) => {
    e.preventDefault();
    const a = e.shiftKey && anchor.current?.kind === 'col' ? anchor.current.i : i;
    if (!e.shiftKey) anchor.current = { kind: 'col', i };
    selectCol(g.el, a, i);
  };
  const pickRow = (i: number, e: React.MouseEvent) => {
    e.preventDefault();
    const a = e.shiftKey && anchor.current?.kind === 'row' ? anchor.current.i : i;
    if (!e.shiftKey) anchor.current = { kind: 'row', i };
    selectRow(g.el, a, i);
  };

  return (
    <div className="tt-layer">
      <button className="tt-handle" style={{ left: g.x - 18, top: g.y - 18 }} title="Chọn cả bảng" onMouseDown={(e) => e.preventDefault()} onClick={() => selectTable(g.el)}>
        <Move size={11} />
      </button>
      <div className="tt-size" style={{ left: g.x + g.w + 2, top: g.y + g.h + 2 }} title="Kéo để đổi kích thước bảng" onMouseDown={startSizeDrag} />
      {/* chọn cột: mép trên mỗi cột */}
      {g.cols.slice(0, -1).map((x, i) => (
        <div key={'cs' + i} className="tt-colsel" style={{ left: x, top: g.y - 9, width: g.cols[i + 1] - x, height: 9 }} title="Chọn cột (Shift: chọn nhiều cột)" onMouseDown={(e) => pickCol(i, e)} />
      ))}
      {/* chọn hàng: mép trái mỗi hàng */}
      {g.rows.slice(0, -1).map((y, i) => (
        <div key={'rs' + i} className="tt-rowsel" style={{ left: g.x - 11, top: y, width: 10, height: g.rows[i + 1] - y }} title="Chọn hàng (Shift: chọn nhiều hàng)" onMouseDown={(e) => pickRow(i, e)} />
      ))}
      {/* dấu + chèn cột */}
      {g.cols.map((x, i) => (
        <div key={'pc' + i} className="tt-plus-wrap col" style={{ left: x - 8, top: g.y - 30, ['--len' as string]: g.h + 26 + 'px' }}>
          <button className="tt-plus" title={i === g.cols.length - 1 ? 'Chèn cột vào cuối' : 'Chèn cột tại đây'} onMouseDown={(e) => e.preventDefault()} onClick={() => { insertColAt(g.el, i); refresh(); }}>
            <Plus size={10} strokeWidth={3} />
          </button>
        </div>
      ))}
      {/* dấu + chèn hàng */}
      {g.rows.map((y, i) => (
        <div key={'pr' + i} className="tt-plus-wrap row" style={{ left: g.x - 30, top: y - 8, ['--len' as string]: g.w + 26 + 'px' }}>
          <button className="tt-plus" title={i === g.rows.length - 1 ? 'Chèn hàng vào cuối' : 'Chèn hàng tại đây'} onMouseDown={(e) => e.preventDefault()} onClick={() => { insertRowAt(g.el, i); refresh(); }}>
            <Plus size={10} strokeWidth={3} />
          </button>
        </div>
      ))}
      {/* kéo đường kẻ cột */}
      {g.cols.slice(1, -1).map((x, k) => (
        <div key={'cr' + k} className="tt-colresize" style={{ left: x - 3, top: g.y, height: g.h }} title="Kéo để đổi độ rộng cột" onMouseDown={(e) => startColDrag(k + 1, e)} />
      ))}
    </div>
  );
}
