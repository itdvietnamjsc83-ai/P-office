
import { useFollow } from './follow';
import { drawLines, endLater, foldTable, liveOf, perFrame, type Fold } from './table-fold';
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
/** bảng có ô gộp dọc: vị trí cột phải tính theo lưới (ô ở hàng trên phủ xuống không nằm trong hàng dưới) */
const hasRowSpan = (t: Element | null | undefined) => !!t?.querySelector(':scope > * > tr > [rowspan]:not([rowspan="1"])');
export function colIndex(cell: HTMLTableCellElement) {
  const t = cell.closest('table');
  if (t && hasRowSpan(t)) return gridOf(t).pos.get(cell)?.c0 ?? 0;
  let i = 0;
  let c = cell.previousElementSibling as HTMLTableCellElement | null;
  while (c) { i += c.colSpan || 1; c = c.previousElementSibling as HTMLTableCellElement | null; }
  return i;
}
export function cellAt(row: HTMLTableRowElement, col: number): HTMLTableCellElement | null {
  const t = row.closest('table');
  if (t && hasRowSpan(t)) return gridOf(t).grid[rowsOf(t).indexOf(row)]?.[col] ?? null;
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
/** danh sách sống của trình duyệt: hỏi nhiều lần mỗi phím gõ mà chưa bôi đen ô nào thì không phải duyệt lại cả tài liệu dài */
let tselLive: HTMLCollectionOf<Element> | null = null;
export function selectedCells(t?: HTMLTableElement | null): HTMLTableCellElement[] {
  if (!(tselLive ??= document.getElementsByClassName('tsel')).length) return [];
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
  markCells(Array.from(new Set(gridOf(t).grid.flatMap((r) => r.slice(Math.min(c0, c1), Math.max(c0, c1) + 1))).values()).filter(Boolean));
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
    const has = (c: HTMLElement) => c.dataset.diag === v || c.dataset.diag === 'both', other = v === 'down' ? 'up' : 'down', all = cells.every(has);
    cells.forEach((c) => {
      const o = c.dataset.diag === other || c.dataset.diag === 'both'; delete c.dataset.bd0; // bd0 còn thì khi lưu ghi lại viền gốc của tệp, mất nét chéo
      if (all) { if (o) c.dataset.diag = other; else delete c.dataset.diag; } else c.dataset.diag = o ? 'both' : v;
    });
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
/** Định dạng chữ của ô mới: theo dấu đoạn của ô mẫu như Word (đoạn đọc từ tệp: data-mrpr; đoạn soạn tại đây: định dạng phủ trọn cả đoạn) */
const markSeed = (p0: HTMLElement): HTMLElement | null => {
  let top: HTMLElement | null = null, end: HTMLElement | null = null;
  const add = (e: HTMLElement) => { if (end) end.appendChild(e); else top = e; end = e; };
  if (p0.hasAttribute('data-ox')) {
    const m = p0.dataset.mrpr ?? '', val = (k: string) => new RegExp(`<w:${k}(?: [^>]*?w:val="([^"]*)")?[^>]*/>`).exec(m), on = (k: string) => { const v = val(k); return !!v && !/^(0|false|off|none)$/.test(v[1] ?? ''); };
    const base = getComputedStyle(p0), sz = +(val('sz')?.[1] ?? 0) / 2, col = val('color')?.[1] ?? '', ff = /<w:rFonts [^>]*w:ascii="([^"]+)"/.exec(m)?.[1];
    if (on('b') && +base.fontWeight < 600) add(document.createElement('b'));
    if (on('i') && base.fontStyle === 'normal') add(document.createElement('i'));
    if (on('u')) add(document.createElement('u'));
    const css: [string, string][] = [];
    if (/^[0-9a-f]{6}$/i.test(col)) css.push(['color', '#' + col]);
    if (sz && Math.abs(sz - parseFloat(base.fontSize) * 0.75) > 0.2) css.push(['font-size', sz + 'pt']);
    if (ff && !base.fontFamily.split(',')[0].includes(ff)) css.push(['font-family', `"${ff}"`]);
    if (css.length) { const sp = document.createElement('span'); for (const [k, v] of css) sp.style.setProperty(k, v); add(sp); }
    return top;
  }
  for (let e: HTMLElement = p0; ;) {
    const kids = Array.from(e.childNodes).filter((n) => !(n.nodeType === 3 && !(n as Text).data.replace(/\u200b/g, '')) && n.nodeName !== 'BR');
    const k = kids.length === 1 && kids[0].nodeType === 1 ? kids[0] as HTMLElement : null;
    if (!k || !/^(B|STRONG|I|EM|U|S|SPAN|FONT)$/.test(k.tagName) || k.className || k.contentEditable === 'false' || Object.keys(k.dataset).length) return top;
    add(k.cloneNode(false) as HTMLElement); e = k;
  }
};
/** Ô mới mang định dạng của ô mẫu (nền, viền, căn, kiểu đoạn) nhưng không chép chữ – như Word khi chèn hàng/cột */
const cellLike = (src: HTMLTableCellElement | null | undefined, tag: string) => {
  const n = document.createElement(tag);
  if (src) {
    const st = src.getAttribute('style'); if (st) n.setAttribute('style', st);
    const cls = src.className.replace(/\btsel\b/g, '').trim(); if (cls) n.className = cls;
    const p0 = src.querySelector<HTMLElement>('p, h1, h2, h3, h4, h5, h6');
    if (p0) {
      const np = document.createElement(p0.tagName.toLowerCase());
      for (const k of ['style', 'class', 'data-ps', 'data-csp', 'data-wc', 'data-tabs', 'data-keep', 'data-mrpr']) { const v = p0.getAttribute(k); if (v) np.setAttribute(k, v); } // cả định dạng dấu đoạn: ô mới giữ cỡ, phông như Word
      if (p0.hasAttribute('data-push')) np.style.marginTop = p0.getAttribute('data-omt') ?? ''; // lề đẩy trang của ô mẫu
      const seed = markSeed(p0);
      if (seed) { let e = seed; while (e.firstElementChild) e = e.firstElementChild as HTMLElement; e.innerHTML = '<br>'; np.appendChild(seed); } else np.innerHTML = '<br>';
      n.appendChild(np); return n;
    }
  }
  n.innerHTML = '<br>';
  return n;
};
/** lề đối xứng: hàng ở trang chẵn được vẽ dời ngang (layout.mirrorBlocks đặt translate) – khoảng dời theo px tài liệu */
export const rowShift = (row: Element | null | undefined) => parseFloat((row as HTMLElement | null)?.style?.translate ?? '') || 0;
/** hàng ở độ cao y (tọa độ màn hình); phía trên bảng: hàng đầu, phía dưới: hàng cuối */
const rowAt = (rows: HTMLTableRowElement[], y: number) => {
  let a = 0, b = rows.length - 1;
  while (a < b) { const m = (a + b + 1) >> 1; if (rows[m].getBoundingClientRect().top <= y) a = m; else b = m - 1; }
  return rows[a];
};
/** Bề rộng từng cột lưới (px tài liệu) đang hiện trên trang, đúng cả khi có ô gộp */
export function gridWidths(t: HTMLTableElement): number[] {
  const { pos } = gridOf(t), n = colCount(t), r = t.getBoundingClientRect(), z = r.width / (t.offsetWidth || 1) || 1;
  const xs: (number | undefined)[] = Array(n + 1).fill(undefined);
  pos.forEach((b, c) => { const q = c.getBoundingClientRect(), d = rowShift(c.parentElement); xs[b.c0] ??= (q.left - r.left) / z - d; xs[b.c1 + 1] ??= (q.right - r.left) / z - d; });
  xs[0] ??= 0; xs[n] ??= r.width / z;
  for (let i = 1; i < n; i++) if (xs[i] === undefined) { let j = i; while (xs[j] === undefined) j++; const a = xs[i - 1]!, b = xs[j]!; for (let k = i; k < j; k++) xs[k] = a + ((b - a) * (k - i + 1)) / (j - i + 1); }
  return Array.from({ length: n }, (_, i) => Math.max(1, xs[i + 1]! - xs[i]!));
}
const R2 = (v: number) => Math.round(v * 100) / 100;
/** Ghi bề rộng cột vào lưới bảng và vào từng ô (tcW) – lúc sửa, khi lưu và khi mở lại cùng một độ rộng */
export function setGrid(t: HTMLTableElement, px: number[], keepW = false) {
  const ws = px.map((w) => Math.round(w * 15) / 15); // tròn tới 1 twip như Word lưu, để lưu rồi mở lại xuống dòng y hệt
  t.querySelector(':scope > colgroup')?.remove();
  const cg = document.createElement('colgroup');
  ws.forEach((w) => { const c = document.createElement('col'); c.style.width = R2(w * 0.75) + 'pt'; cg.appendChild(c); });
  t.prepend(cg);
  t.style.tableLayout = 'fixed';
  if (!keepW) t.style.width = R2(ws.reduce((a, b) => a + b, 0) * 0.75) + 'pt';
  gridOf(t).pos.forEach((b, c) => {
    // ô nay có bề rộng cố định: w:noWrap hết tác dụng như trong Word (và như khi mở lại tệp), chữ dài xuống dòng thay vì tràn sang ô bên
    if (c.style.whiteSpace === 'nowrap') { c.style.whiteSpace = ''; c.dataset.nw = '1'; }
    c.style.width = R2(ws.slice(b.c0, b.c1 + 1).reduce((x, y) => x + y, 0) * 0.75) + 'pt';
  });
}
const pctW = (t: HTMLTableElement) => /%\s*$/.test(t.style.width);
/** Chèn hàng trước hàng thứ at; from: hàng lấy định dạng (mặc định hàng ngay trên chỗ chèn, như Word). Ô gộp dọc vắt qua chỗ chèn thì
 *  kéo dài thêm một hàng; hàng mới có cùng cách gộp ngang với hàng mẫu */
export function insertRowAt(t: HTMLTableElement, at: number, from?: number) {
  const rows = rowsOf(t);
  const ref = rows[Math.min(at, rows.length - 1)] ?? rows[0];
  const si = Math.max(0, Math.min(rows.length - 1, from ?? (at > 0 ? at - 1 : 0))), src = rows[si];
  const { grid } = gridOf(t), n = colCount(t);
  const tr = document.createElement('tr');
  const srcStyle = src?.getAttribute('style'); if (srcStyle) tr.setAttribute('style', srcStyle);
  for (const k of ['data-nosplit', 'data-hrule']) { const v = src?.getAttribute(k); if (v) tr.setAttribute(k, v); }
  let last: HTMLTableCellElement | null = null; // ô mẫu của ô vừa thêm
  for (let i = 0; i < n; i++) {
    const up = at > 0 ? grid[at - 1]?.[i] : undefined;
    if (up && at < rows.length && grid[at]?.[i] === up) { if (grid[at - 1][i - 1] !== up) up.rowSpan += 1; last = null; continue; }
    const sc = src ? grid[si]?.[i] ?? null : null;
    if (sc && last === sc && grid[si][i - 1] === sc) { (tr.lastElementChild as HTMLTableCellElement).colSpan += 1; continue; }
    last = sc;
    tr.appendChild(cellLike(sc, 'td'));
  }
  if (at >= rows.length) ref.parentElement!.appendChild(tr);
  else ref.parentElement!.insertBefore(tr, ref);
  return tr;
}
/** Chèn cột trước cột thứ at; from: cột lấy định dạng (mặc định cột ngay bên trái chỗ chèn). Cột mới rộng bằng cột mẫu; bảng tự co các cột
 *  để giữ nguyên bề rộng (bảng đặt độ rộng cố định thì rộng thêm) */
export function insertColAt(t: HTMLTableElement, at: number, from?: number) {
  const fi = from ?? (at > 0 ? at - 1 : 0);
  const ws = gridWidths(t), sum0 = ws.reduce((a, b) => a + b, 0);
  const { grid, pos } = gridOf(t);
  const rows = rowsOf(t), done = new Set<HTMLTableCellElement>();
  rows.forEach((r, ri) => {
    const L = at > 0 ? grid[ri]?.[at - 1] : undefined, R = grid[ri]?.[at];
    if (L && L === R) { if (!done.has(L)) { done.add(L); L.colSpan += 1; } return; } // ô gộp ngang phủ qua chỗ chèn: rộng thêm một cột
    const ref = Array.from(r.cells).find((c) => (pos.get(c)?.c0 ?? 0) >= at) ?? null;
    const like = grid[ri]?.[fi] ?? r.cells[0];
    const n = cellLike(like, like?.tagName === 'TH' ? 'th' : 'td') as HTMLTableCellElement;
    if (like?.dataset.hdr) n.dataset.hdr = like.dataset.hdr; // hàng tiêu đề lặp lại: ô mới cũng thuộc hàng tiêu đề
    r.insertBefore(n, ref);
  });
  const nw = ws[Math.min(fi, ws.length - 1)]; ws.splice(at, 0, nw);
  if (t.dataset.fixed !== '1') { const k = sum0 / (sum0 + nw); ws.forEach((w, i) => (ws[i] = w * k)); }
  setGrid(t, ws, t.dataset.fixed !== '1' && pctW(t));
}
export function deleteRows(t: HTMLTableElement, idx: number[]) {
  for (const i of [...new Set(idx)].sort((a, b) => b - a)) {
    const rows = rowsOf(t), r = rows[i]; if (!r) continue;
    const { grid, pos } = gridOf(t);
    new Set(grid[i]).forEach((c) => {
      if (!c || (c.rowSpan || 1) < 2) return;
      c.rowSpan -= 1;
      if (c.parentElement === r && rows[i + 1]) { // ô gộp dọc bắt đầu ở hàng bị xóa: phần còn lại chuyển xuống hàng dưới
        const c0 = pos.get(c)!.c0, ref = Array.from(rows[i + 1].cells).find((x) => (pos.get(x)?.c0 ?? 0) > c0) ?? null;
        rows[i + 1].insertBefore(c, ref);
      }
    });
    r.remove();
  }
  if (!t.rows.length) t.remove();
}
/** Xóa cột: các cột còn lại giữ nguyên độ rộng (bảng hẹp lại), ô gộp ngang bớt một cột */
export function deleteCols(t: HTMLTableElement, idx: number[]) {
  const ws = gridWidths(t);
  for (const c of [...new Set(idx)].sort((a, b) => b - a)) {
    new Set(gridOf(t).grid.map((r) => r[c])).forEach((x) => { if (!x) return; if ((x.colSpan || 1) > 1) x.colSpan -= 1; else x.remove(); });
    ws.splice(c, 1);
  }
  rowsOf(t).forEach((r) => { if (!r.cells.length) r.remove(); });
  if (!ws.length || !t.rows.length) { t.remove(); return; }
  setGrid(t, ws);
}
/** Gộp các ô đã chọn (cùng một hàng hoặc một khối chữ nhật) */
export function mergeCells(cells: HTMLTableCellElement[]): boolean {
  if (cells.length < 2) return false;
  const rows = [...new Set(cells.map((c) => (c.parentElement as HTMLTableRowElement).rowIndex))].sort((a, b) => a - b);
  const t = cells[0].closest('table')!;
  const first = cells[0];
  // như Word: ô trống không để lại đoạn trống; mỗi ô có chữ thành (các) đoạn riêng, không chèn dấu cách lạ giữa hai đoạn
  const full = cells.filter((c) => (c.textContent ?? '').replace(/[\u200b\s]/g, '') || c.querySelector(FULL_CELL));
  const block = (c: Element) => !!c.querySelector(':scope > p, :scope > ul, :scope > ol, :scope > table, :scope > div, :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6');
  const html = full.length < 2 ? full[0]?.innerHTML ?? first.innerHTML : full.map((c) => (block(c) ? c.innerHTML : `<p>${c.innerHTML.replace(/<br>$/, '')}</p>`)).join('');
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
const FULL_CELL = 'img, svg, table, .eq, .kobj, .chart, .shape, .fld, .bm';
/** Các ô có xếp thành một khối chữ nhật kín không (mới gộp được) */
export function isBlock(cells: HTMLTableCellElement[]): boolean {
  const t = cells[0]?.closest('table'); if (!t || cells.some((c) => c.closest('table') !== t)) return false;
  const { grid, pos } = gridOf(t), bs = cells.map((c) => pos.get(c)!), set = new Set(cells);
  const r0 = Math.min(...bs.map((b) => b.r0)), r1 = Math.max(...bs.map((b) => b.r1)), c0 = Math.min(...bs.map((b) => b.c0)), c1 = Math.max(...bs.map((b) => b.c1));
  for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) { const x = grid[r]?.[c]; if (x && !set.has(x)) return false; }
  return true;
}
/** Tách một ô thành cols cột × rows hàng. Các ô khác của bảng giữ nguyên chỗ và bề rộng: cột lưới mới nằm trong ô khác thì ô đó rộng thêm một
 *  cột lưới (colSpan), hàng mới thì các ô cùng hàng cao thêm (rowSpan) – như Word. Trả về các ô mới theo thứ tự đọc. */
export function splitCell(c: HTMLTableCellElement, cols: number, rows: number): HTMLTableCellElement[] {
  const t = c.closest('table')!, tag = c.tagName.toLowerCase(), keepW = pctW(t);
  const p0 = gridOf(t).pos.get(c); if (!p0) return [c];
  /* 1. cột: thêm đường lưới còn thiếu ở các vị trí chia đều */
  const ws = gridWidths(t), w = ws.slice(p0.c0, p0.c1 + 1).reduce((a, b) => a + b, 0);
  const cuts: number[] = [p0.c0]; // cột lưới bắt đầu của từng ô mới
  for (let k = 1; k < cols; k++) {
    const x = (w * k) / cols; let i = p0.c0, acc = 0;
    while (acc + ws[i] < x - 0.75) acc += ws[i++];
    if (Math.abs(acc + ws[i] - x) <= 0.75) { cuts.push(i + 1); continue; } // đã có đường lưới ở đó (ô gộp ngang)
    new Set(gridOf(t).grid.map((r) => r[i])).forEach((q) => { if (q) q.colSpan = (q.colSpan || 1) + 1; });
    ws.splice(i, 1, x - acc, ws[i] - (x - acc)); cuts.push(i + 1);
  }
  /* 2. hàng: ô đang chiếm m hàng; cần nhiều hơn thì thêm hàng ngay dưới hàng cuối của ô */
  const m = p0.r1 - p0.r0 + 1;
  for (let k = m; k < rows; k++) {
    const { grid } = gridOf(t), all = rowsOf(t), src = all[p0.r1], tr = src.cloneNode(false) as HTMLTableRowElement; tr.removeAttribute('id');
    new Set(grid[p0.r1]).forEach((q) => { if (q) q.rowSpan = (q.rowSpan || 1) + 1; });
    src.after(tr);
  }
  /* 3. chia ô */
  const { pos } = gridOf(t), all = rowsOf(t), b = pos.get(c)!, H = b.r1 - b.r0 + 1, out: HTMLTableCellElement[] = [];
  const ends = [...cuts.slice(1), b.c1 + 1], base = Math.floor(H / rows), more = H % rows;
  for (let i = 0, r = b.r0; i < rows; i++) {
    const span = base + (i < more ? 1 : 0), row = all[r];
    const ref = i ? Array.from(row.cells).find((x) => (pos.get(x)?.c0 ?? 0) > b.c0 && x !== c) ?? null : c.nextElementSibling;
    cuts.forEach((c0, j) => {
      let n = c;
      if (i || j) { n = cellLike(c, tag) as HTMLTableCellElement; if (c.dataset.hdr) n.dataset.hdr = c.dataset.hdr; row.insertBefore(n, ref); }
      n.colSpan = Math.max(1, ends[j] - c0); n.rowSpan = span; out.push(n);
    });
    r += span;
  }
  setGrid(t, ws, keepW);
  return out;
}
/** Lệnh Tách ô: một ô hoặc nhiều ô đang chọn. merge: gộp các ô lại trước rồi mới chia (chữ của từng ô lần lượt vào các ô mới) */
export function splitCells(cells: HTMLTableCellElement[], cols: number, rows: number, merge: boolean): HTMLTableCellElement[] {
  if (merge && cells.length > 1 && isBlock(cells)) {
    const texts = cells.filter((x) => (x.textContent ?? '').replace(/[\u200b\s]/g, '') || x.querySelector(FULL_CELL)).map((x) => x.innerHTML);
    if (!mergeCells(cells)) return [];
    const out = splitCell(cells[0], cols, rows);
    if (texts.length > 1) {
      const block = (h: string) => (/^\s*<(p|ul|ol|table|div|h[1-6])\b/i.test(h) ? h : `<p>${h.replace(/<br>$/, '')}</p>`);
      const last = out.length - 1; out.forEach((x, i) => { const h = i < last ? texts.slice(i, i + 1) : texts.slice(last); if (h.length) x.innerHTML = h.length > 1 ? h.map(block).join('') : h[0]; });
    }
    return out;
  }
  return cells.flatMap((c) => splitCell(c, cols, rows));
}
/** Phân bố đều: mọi cột rộng bằng nhau, bề rộng bảng không đổi */
export function distributeCols(t: HTMLTableElement) {
  const ws = gridWidths(t), w = ws.reduce((a, b) => a + b, 0) / ws.length;
  setGrid(t, ws.map(() => w), pctW(t));
}
/** Tự vừa nội dung: cột rộng theo chữ dài nhất, không vượt vùng chữ; ghi lại bề rộng vừa tính để tệp lưu mở ra vẫn vậy */
export function autofit(t: HTMLTableElement) {
  t.querySelector(':scope > colgroup')?.remove();
  delete t.dataset.fixed; delete t.dataset.af;
  gridOf(t).pos.forEach((_, c) => { c.style.width = ''; });
  t.style.tableLayout = 'auto'; t.style.width = 'auto';
  setGrid(t, gridWidths(t));
  t.dataset.autofit = '1';
}

/* ---------- kéo đường kẻ cột, cạnh bảng, đường kẻ hàng như Word ----------
   Word: kéo đường kẻ trong = đổi hai cột kề nhau (bảng giữ bề rộng), giữ Shift = chỉ đổi cột bên trái (bảng rộng/hẹp theo);
   kéo cạnh trái/phải = đổi cột đầu/cuối, bảng được tràn ra ngoài lề (tới mép giấy); kéo đường kẻ hàng = chiều cao tối thiểu của hàng. */
const MINW = 18; // px – cột hẹp nhất khi kéo
/** Các đường kẻ cột nhìn thấy (tọa độ màn hình) và chỗ của chúng trong lưới cột: đường k gồm các mép lưới lo[k]…hi[k]. Tệp Word hay có cột lưới
    không ô nào bắt đầu ở đó (không phải đường kẻ), hoặc mép ô hàng tổng lệch hàng trên một hai px (kéo cùng nhau như một đường).
    at: hàng đang trỏ tới – bảng qua nhiều trang có lề đối xứng thì mép theo trang của hàng đó */
export function colLines(t: HTMLTableElement, at?: HTMLElement | null): { xs: number[]; lo: number[]; hi: number[] } {
  const r = t.getBoundingClientRect(), z = r.width / (t.offsetWidth || 1) || 1, d = rowShift(at) * z, n = colCount(t);
  const cell: ([HTMLTableCellElement, boolean] | undefined)[] = Array(n + 1).fill(undefined), cnt: number[] = Array(n + 1).fill(0);
  gridOf(t).pos.forEach((b, c) => { cnt[b.c0]++; cnt[b.c1 + 1]++; cell[b.c0] ??= [c, false]; if (!cell[b.c1 + 1] || (cell[b.c1 + 1]![1] && b.c1 === b.c0)) cell[b.c1 + 1] = [c, true]; });
  const out = { xs: [r.left + d], lo: [0], hi: [0] };
  let best = Infinity;
  for (let i = 1; i <= n; i++) {
    const q = cell[i]; if (!q && i < n) continue;
    const bx = q?.[0].getBoundingClientRect(), x = i === n || !bx ? r.right + d : (q![1] ? bx.right : bx.left) - rowShift(q![0].parentElement) * z + d, k = out.xs.length - 1;
    if (x - out.xs[k] < 4 * z && (k > 0 || i === n)) { out.hi[k] = i; if (i === n || cnt[i] > best) { out.xs[k] = x; best = cnt[i]; } } // cùng một đường
    else { out.xs.push(x); out.lo.push(i); out.hi.push(i); best = cnt[i]; }
  }
  return out;
}
export const colEdges = (t: HTMLTableElement, at?: HTMLElement | null): number[] => colLines(t, at).xs;
/** khung trang giấy chứa bảng – giới hạn kéo tràn lề */
const pageBox = (t: HTMLElement) => t.closest<HTMLElement>('.body-sec, .page')?.getBoundingClientRect();
/** Hàng vắt qua trang: đỉnh (tọa độ màn hình) của phần nằm ở trang cuối, tức ngay dưới lề trên hoặc hàng tiêu đề lặp lại; null: hàng nằm gọn một trang */
export function lastPieceTop(row: HTMLTableRowElement): number | null {
  const q = row.getBoundingClientRect(), t = row.closest('table')!, sec = row.closest('.body-sec'), fl = sec?.querySelector<HTMLElement>('.body-flow');
  if (!sec || !fl || t.parentElement?.closest('table') || !(q.height > 0)) return null;
  const sh = Array.from(sec.querySelectorAll<HTMLElement>(':scope > .sheet')), bx = (i: number) => sh[i].getBoundingClientRect();
  const at = (y: number) => { let a = 0, b = sh.length - 1; while (a < b) { const m = (a + b) >> 1; if (y <= bx(m).bottom) b = m; else a = m + 1; } return a; };
  if (!sh.length) return null; const k = at(q.bottom - 1); if (k === at(q.top + 1)) return null;
  const s = bx(k), z = s.height / (sh[k].offsetHeight || s.height); let m = 0; try { m = JSON.parse(fl.dataset.margins || '{}').t?.[k] ?? 0; } catch { /* chưa chia trang */ }
  let y = s.top + m * z;
  fl.querySelectorAll<HTMLElement>(':scope > .pg-ovl > table.pg-hdr').forEach((h) => { if ((h as HTMLElement & { __t?: HTMLElement }).__t !== t) return; const r = h.getBoundingClientRect(); if (r.top >= s.top && r.bottom <= s.bottom) y = Math.max(y, r.bottom); });
  return y < q.bottom ? y : null;
}
/** độ cao phân trang thêm vào hàng vắt trang (khoảng sang trang, đoạn bị đẩy) – để tính chiều cao thật của hàng */
const pageExtra = (row: HTMLTableRowElement) => lastPieceTop(row) === null ? 0 : Math.max(0, ...Array.from(row.cells).filter((c) => c.rowSpan === 1).map((c) => {
  let s = 0;
  c.querySelectorAll<HTMLElement>('.pg-gap').forEach((g) => (s += g.getBoundingClientRect().height));
  c.querySelectorAll<HTMLElement>('[data-push]').forEach((b) => (s += Math.max(0, (parseFloat(b.style.marginTop) || 0) - (parseFloat(b.dataset.omt ?? '') || 0))));
  return s;
}));
const ROW_MAX = 2112; // 55,87 cm: chiều cao hàng lớn nhất của Word
/** Chiều cao hàng (px tài liệu, cả đường kẻ dưới) như Word ghi: ít nhất, hoặc chính xác nếu hàng đang đặt chính xác. Ghi đúng dạng lúc mở tệp để lưu rồi mở lại
    vẫn cao như cũ và chia trang như cũ. */
export function setRowMin(row: HTMLTableRowElement, h: number, /** h là số pt người dùng nhập, chưa gồm đường kẻ */ asPt = false) {
  const v = Math.max(asPt ? 1 : 8, Math.min(ROW_MAX, h));
  if (row.dataset.hrule === 'exact') { row.style.height = Math.round(v * 4) / 4 + 'px'; return; }
  let bw = parseFloat(row.dataset.hbw ?? '');
  if (!(bw >= 0)) { bw = Math.max(0, ...Array.from(row.cells).map((c) => parseFloat(getComputedStyle(c).borderBottomWidth) || 0)); if (bw && bw <= 1) bw = 2 / 3; }
  const pt = asPt ? v : Math.max(1, Math.round((v - bw) * 15) / 20);
  row.style.height = `calc(${pt}pt + ${bw.toFixed(3)}px)`; row.dataset.hmin = ((pt * 4) / 3 + bw).toFixed(2); row.dataset.hbw = bw.toFixed(2);
}
/** bỏ chiều cao riêng của hàng */
export const clearRowMin = (row: HTMLTableRowElement) => { row.style.height = ''; delete row.dataset.hmin; delete row.dataset.hbw; };
export type ColDragInfo = { widths: number[]; i: number; dx: number; /** các đường kẻ cột lúc này (tọa độ màn hình) – chỉ có khi bảng dài đang gấp */ xs?: number[] };
/** Bắt đầu kéo mép cột i (0 = cạnh trái bảng, n = cạnh phải). Trả về hàm hủy. */
export function beginColDrag(t: HTMLTableElement, i: number, x0: number, zf: number, o: { shift?: boolean; onMove?: (d: ColDragInfo) => void; onEnd?: (changed: boolean) => void } = {}) {
  const { xs, lo, hi } = colLines(t);
  const widths = xs.slice(1).map((x, k) => (x - xs[k]) / zf);
  const n = widths.length;
  const grid0 = gridWidths(t); // mọi cột lưới, kể cả cột không có đường kẻ riêng
  widths.forEach((w, k) => { const a = hi[k], b = lo[k + 1]; let d = w; for (let j = a; j < b; j++) d -= grid0[j]; if (b > a) grid0[b - 1] = Math.max(1, grid0[b - 1] + d); }); // khớp với đường đang thấy (viền ngoài)
  /** cột nhìn thấy k rộng thêm d: đổi cột lưới sát đường đang kéo trước, hết chỗ mới sang cột lưới kế */
  const grow = (g: number[], k: number, d: number, fromRight: boolean) => {
    const a = hi[k], b = lo[k + 1];
    for (let j = 0; j < b - a && Math.abs(d) > 1e-6; j++) { const c = fromRight ? b - 1 - j : a + j, v = Math.max(1, g[c] + d); d -= v - g[c]; g[c] = v; }
  };
  const ml0 = parseFloat(getComputedStyle(t).marginLeft) || 0;
  const pb = pageBox(t), tr = t.getBoundingClientRect();
  const roomL = pb ? Math.max(0, (tr.left - pb.left) / zf) : 1e5;
  const room0 = pb ? Math.max(0, (pb.right - tr.right) / zf) : 1e5, au = [t.style.marginLeft, t.style.marginRight].map((v) => v === 'auto');
  const roomR = au[0] ? (au[1] ? 2 * Math.min(roomL, room0) : roomL) : room0; // bảng căn giữa nở đều hai bên, căn phải nở sang trái
  let cols: HTMLElement[] | null = null, fold: Fold | null = null;
  let changed = false, T = t; // T: bảng đang thấy – bảng dài thì là bảng đóng thế (table-fold.ts), thả chuột mới ghi vào bảng thật
  const freeze = () => {
    // cố định độ rộng cột bằng colgroup (như Word khi kéo: bảng chuyển sang độ rộng cố định)
    T.querySelector(':scope > colgroup')?.remove();
    const cg = document.createElement('colgroup');
    grid0.forEach((w) => { const c = document.createElement('col'); c.style.width = w + 'px'; cg.appendChild(c); });
    T.prepend(cg);
    T.style.tableLayout = 'fixed';
    if (i === 0) { T.style.marginLeft = ml0 + 'px'; T.style.marginRight = ''; } // kéo cạnh trái: bảng thụt theo lề (bỏ căn giữa/phải)
    cols = Array.from(cg.children) as HTMLElement[];
    // viền ngoài (gộp viền) làm bảng rộng hơn tổng cột ~1px: trừ vào cột cuối để kéo nhiều lần bảng không nở dần
    const sum = grid0.reduce((a, b) => a + b, 0), m = grid0.length - 1;
    T.style.width = sum + 'px';
    const extra = T.getBoundingClientRect().width / zf - sum;
    if (Math.abs(extra) > 0.2 && Math.abs(extra) < 6 && widths[n - 1] - extra > MINW && grid0[m] - extra > 1) { widths[n - 1] -= extra; grid0[m] -= extra; cols[m].style.width = grid0[m] + 'px'; T.style.width = sum - extra + 'px'; }
  };
  const step = perFrame((cx: number) => {
    let dx = (cx - x0) / zf;
    if (!cols && Math.abs(dx) < 1) return;
    if (!cols) { fold = foldTable(t, zf); if (fold) T = fold.t; freeze(); }
    const w = widths.slice(), gw = grid0.slice();
    if (i <= 0) { dx = Math.max(-roomL, Math.min(widths[0] - MINW, dx)); w[0] = widths[0] - dx; T.style.marginLeft = ml0 + dx + 'px'; }
    else if (i >= n) { dx = Math.max(MINW - widths[n - 1], Math.min(roomR, dx)); w[n - 1] = widths[n - 1] + dx; }
    else if (o.shift) { dx = Math.max(MINW - widths[i - 1], Math.min(roomR, dx)); w[i - 1] = widths[i - 1] + dx; }
    else { dx = Math.max(MINW - widths[i - 1], Math.min(widths[i] - MINW, dx)); w[i - 1] = widths[i - 1] + dx; w[i] = widths[i] - dx; }
    if (i > 0) grow(gw, Math.min(i, n) - 1, w[Math.min(i, n) - 1] - widths[Math.min(i, n) - 1], true);
    if (i < n && !(o.shift && i > 0)) grow(gw, Math.max(0, i), w[Math.max(0, i)] - widths[Math.max(0, i)], false);
    gw.forEach((v, k) => (cols![k].style.width = Math.round(v * 100) / 100 + 'px'));
    T.style.width = Math.round(gw.reduce((a, b) => a + b, 0) * 100) / 100 + 'px';
    changed = Math.abs(dx) >= 0.5;
    fold?.sync(gw);
    let x = T.getBoundingClientRect().left;
    o.onMove?.({ widths: w, i, dx, xs: fold ? [x, ...w.map((v) => (x += v * zf))] : undefined });
    drawLines(t);
  });
  const mm = (ev: MouseEvent) => { ev.preventDefault(); step.put(ev.clientX); };
  const up = () => { window.removeEventListener('mousemove', mm, true); window.removeEventListener('mouseup', up, true); step.flush();
    if (fold && changed) { // ghi vào bảng thật một lần, không đo gì: dàn trang ngay sau đây mới dàn cả bảng
      t.querySelector(':scope > colgroup')?.remove(); t.prepend(T.querySelector(':scope > colgroup')!.cloneNode(true));
      for (const k of ['tableLayout', 'width', 'marginLeft', 'marginRight'] as const) t.style[k] = T.style[k];
      endLater(fold);
    } else fold?.end();
     fold = null; o.onEnd?.(changed); };
  window.addEventListener('mousemove', mm, true);
  window.addEventListener('mouseup', up, true);
  return up;
}
/** khối đệm cuối ô mà phần chia trang thêm để giữ chiều cao tối thiểu */
const tails = (row: HTMLTableRowElement) => Array.from(row.cells).map((c) => c.lastElementChild as HTMLElement | null).filter((g): g is HTMLElement => !!g?.classList.contains('pg-gap'));
/** kéo đường kẻ dưới của hàng: đặt chiều cao tối thiểu (Word: Chiều cao hàng – Ít nhất) */
export function beginRowDrag(row: HTMLTableRowElement, y0: number, zf: number, o: { onMove?: (h: number, /** mép dưới của hàng khi bảng dài đang gấp */ y?: number) => void; onEnd?: (changed: boolean) => void } = {}) {
  /* Hàng vắt sang trang sau (31/12/2026, KB-003 sổ kịch bản): kéo đáy ở trang sau thì cả hàng cao thêm đúng đoạn kéo, không tính khe giữa hai trang
     (kéo xuống 10 mm rồi lên 5 mm: hàng cao ròng thêm 5 mm). Trong lúc kéo hộp hàng cao cả khoảng giữa hai trang để đường kẻ đi theo chuột; thả chuột mới ghi số thật rồi dàn trang. */
  const q0 = row.getBoundingClientRect(), ex = pageExtra(row) / zf, pt0 = lastPieceTop(row);
  // hàng cao quá mức Word cho phép (55,87 cm, hàng dài nhiều trang): chiều cao đặt chỉ giữ được phần ở trang cuối – kéo đổi phần đó
  const big = pt0 !== null && q0.height / zf - ex + 40 > ROW_MAX, h0 = big ? (q0.bottom - pt0!) / zf : q0.height / zf - ex, over = q0.height / zf - h0;
  const cells = Array.from(row.cells).filter((c) => c.style.height && c.rowSpan === 1); let hh = h0;
  let changed = false, fold: Fold | null = null, R = row, live = cells; // R, live: hàng, ô đang thấy (bảng dài: của bảng đóng thế)
  const t = row.closest('table')!;
  const step = perFrame((cy: number) => {
    const dy = (cy - y0) / zf;
    if (!changed && Math.abs(dy) < 1) return;
    if (!changed) { fold = foldTable(t, zf, () => gridWidths(t)); if (fold) { R = fold.el(row) ?? row; live = cells.map((c) => fold!.el(c) ?? c); } if (over > 0.5) tails(R).forEach((g) => (g.style.display = 'none')); }
    changed = true;
    const h = hh = Math.max(8, Math.min(ROW_MAX, h0 + dy));
    live.forEach((c) => (c.style.height = '')); // chiều cao đặt riêng ở ô (bảng vẽ, bảng dán) không được giữ hàng lại
    if (over > 0.5) R.style.height = h + over + 'px'; else setRowMin(R, h);
    fold?.sync();
    o.onMove?.(h, fold ? R.getBoundingClientRect().bottom : undefined);
    drawLines(t);
  });
  /* Thả chuột: ghi chiều cao thật. Thu quá chữ thì hàng cao theo chữ, không giữ số đo thừa (số đó không thấy được mà còn cấm hàng ngắt qua trang) */
  const rest = () => {
    if (row.dataset.hrule === 'exact') { setRowMin(row, hh); return; }
    const st = R.style.height; R.style.height = ''; const own = R.getBoundingClientRect().height / zf - over; R.style.height = st;
    if (hh < own - 0.5) clearRowMin(row); else setRowMin(row, hh);
  };
  const mm = (ev: MouseEvent) => { ev.preventDefault(); step.put(ev.clientY); };
  const up = () => { window.removeEventListener('mousemove', mm, true); window.removeEventListener('mouseup', up, true); step.flush(); if (changed) { if (fold) cells.forEach((c) => (c.style.height = '')); rest(); endLater(fold); } else fold?.end(); fold = null; o.onEnd?.(changed); };
  window.addEventListener('mousemove', mm, true);
  window.addEventListener('mouseup', up, true);
}
/** kéo nút góc dưới phải: cả bảng to nhỏ theo tỉ lệ như Word – các cột giữ tỉ lệ với nhau, các hàng cũng vậy; kéo ngang thì chiều cao hàng
    không đổi, kéo dọc thì bề rộng cột không đổi */
export function beginSizeDrag(t: HTMLTableElement, x0: number, y0: number, zf: number, o: { onMove?: (folded: boolean) => void; onEnd?: (changed: boolean) => void } = {}) {
  const ws = gridWidths(t), tw = ws.reduce((a, b) => a + b, 0), pb = pageBox(t), room = pb ? Math.max(0, (pb.right - t.getBoundingClientRect().right) / zf) : 1e5;
  const rows = rowsOf(t).map((r) => { const over = pageExtra(r) / zf; return { r, over, h: r.getBoundingClientRect().height / zf - over, own: r.style.height }; }), th = rows.reduce((a, x) => a + x.h, 0);
  let wide = false, tall = false, fold: Fold | null = null, near = rows, kw = 1, kh = 1;
  const tallen = (list: typeof rows, live = true) => list.forEach((x) => { if (kh < 1 && !x.own) x.r.style.height = ''; else if (live && x.over > 0.5) x.r.style.height = x.h * kh + x.over + 'px'; else setRowMin(x.r, x.h * kh); });
  const step = perFrame((q: { x: number; y: number }) => {
    const dx = Math.min(room, (q.x - x0) / zf), dy = (q.y - y0) / zf, on = wide || tall;
    wide ||= Math.abs(dx) >= 4; tall ||= Math.abs(dy) >= 4;
    if (!wide && !tall) return;
    if (!on) { fold = foldTable(t, zf, () => ws); if (fold) near = rows.flatMap((x) => { const r = fold!.el(x.r); return r ? [{ ...x, r }] : []; }); }
    if (wide) {
      kw = Math.max(MINW * ws.length, tw + dx) / tw; const g = ws.map((w) => w * kw);
      if (fold) { const T = fold.t; T.querySelectorAll<HTMLElement>(':scope > colgroup > col').forEach((c, i) => { c.style.width = g[i] + 'px'; }); T.style.width = tw * kw + 'px'; } else setGrid(t, g);
    }
    if (tall) { kh = Math.max(8 * rows.length, th + dy) / th; tallen(near); fold?.scale(kh); }
    fold?.sync(ws.map((w) => w * kw));
    o.onMove?.(!!fold);
    drawLines(t);
  });
  const mm = (ev: MouseEvent) => { ev.preventDefault(); step.put({ x: ev.clientX, y: ev.clientY }); };
  const up = () => {
    window.removeEventListener('mousemove', mm, true); window.removeEventListener('mouseup', up, true); step.flush();
    if (fold) { if (wide) setGrid(t, ws.map((w) => w * kw)); if (tall) tallen(rows, false); endLater(fold); fold = null; } else if (tall) tallen(rows.filter((x) => x.over > 0.5), false);
    o.onEnd?.(wide || tall);
  };
  window.addEventListener('mousemove', mm, true);
  window.addEventListener('mouseup', up, true);
}
/** Đặt bảng vào chỗ (x, y) trên màn hình như Word: bảng hẹp thì chữ chạy bên cạnh, bảng rộng thì xen giữa hai đoạn; chỗ giấy trắng thì đúng độ cao đã thả.
    Vị trí ghi ở data-tpx, data-fy (twip, tính từ lề và từ đoạn neo) → w:tblpPr khi lưu. */
export function placeTable(t: HTMLTableElement, x: number, y: number, zf: number) {
  const box = t.parentElement!, before = t.getBoundingClientRect(), all = (Array.from(box.children) as HTMLElement[]).filter((e) => e !== t && !e.classList.contains('pg-gap') && getComputedStyle(e).position !== 'absolute' && getComputedStyle(e).display !== 'none');
  const sheets = Array.from(document.querySelectorAll<HTMLElement>('.doc-host.act .sheet')).map((e) => e.getBoundingClientRect()), pageOf = (v: number) => { const i = sheets.findIndex((q) => v < q.bottom); return i < 0 ? sheets.length - 1 : i; };
  const st = t.style, rects = () => all.map((e) => { const q = e.getBoundingClientRect(); return { e, top: q.top, bottom: q.bottom }; });
  const old = rects(), wasPage = pageOf(before.top), pg = pageOf(y), page = sheets[pg];
  // cùng trang: chữ phía sau dồn lên chỗ bảng vừa rời đi rồi mới tính chỗ thả; trang khác: các trang vẫn đứng chỗ cũ
  let list = old; if (pg === wasPage) { const d = st.display; st.display = 'none'; list = rects(); st.display = d; }
  const cb = getComputedStyle(box), bq = box.getBoundingClientRect(), cl = bq.left + (parseFloat(cb.paddingLeft) || 0) * zf, cr = bq.right - (parseFloat(cb.paddingRight) || 0) * zf;
  if (page) x = Math.max(page.left + 2, Math.min(x, page.right - Math.min(before.width, page.width) - 2));
  const L = (x - cl) / zf, w = before.width / zf, R = (cr - cl) / zf - L - w, side = Math.max(L, R) >= 96;
  // trả bảng về dạng thường
  if (t.dataset.push !== undefined) { delete t.dataset.push; delete t.dataset.omt; }
  for (const k of ['float', 'margin', 'shape-outside']) st.removeProperty(k); for (const k of ['float', 'fx', 'fd', 'fy', 'tpx', 'indb']) delete t.dataset[k];
  const px = (v: number) => (Math.abs(v) < 0.5 ? '' : `${+((v * 72) / 96).toFixed(2)}pt`), tw = (v: number) => String(Math.round(v * 15));
  const on = list.filter((q) => pageOf((q.top + Math.min(q.bottom, q.top + 4)) / 2) <= pg), last = on[on.length - 1];
  const setFloat = (fy: number) => { t.dataset.float = '1'; t.dataset.fx = 'left'; t.dataset.fd = '180,180,0,0'; t.dataset.tpx = tw(L); if (fy > 0.5) t.dataset.fy = tw(fy); };
  if (side) {
    const at = on.find((q) => q.bottom > y + 2) ?? last; if (at) box.insertBefore(t, at.e);
    const fy = at ? Math.max(0, (y - at.top) / zf) : 0, left = R >= L;
    st.float = left ? 'left' : 'right'; st.marginLeft = left ? px(L) : '9pt'; st.marginRight = left ? '9pt' : px(R); setFloat(fy);
    if (fy > 0.5) { st.marginTop = px(fy); st.setProperty('shape-outside', `inset(${px(fy)} 0px 0px 0px) margin-box`); }
    // lề của khối nổi cộng với khoảng cách của đoạn trước: đo lại rồi bù cho đúng chỗ thả
    const off = at && t.isConnected ? (t.getBoundingClientRect().top - y) / zf : 0; if (at && pg === wasPage && Math.abs(off) > 0.5 && Math.abs(off) < 60 && fy - off > 0) { st.marginTop = px(fy - off); st.setProperty('shape-outside', `inset(${px(fy - off)} 0px 0px 0px) margin-box`); }
    return;
  }
  st.marginLeft = px(L);
  const next = on.find((q) => (q.top + q.bottom) / 2 > y);
  // bảng rộng thả giữa danh sách dấu đầu dòng: tách danh sách tại mục gần nhất
  const ul = on.find((q) => q.e.tagName === 'UL' && q.top < y && q.bottom > y);
  if (ul) {
    const li = (Array.from(ul.e.children) as HTMLElement[]).find((c) => { const q = c.getBoundingClientRect(); return (q.top + q.bottom) / 2 > y; });
    if (li && li !== ul.e.firstElementChild) { const c = ul.e.cloneNode(false) as HTMLElement; c.removeAttribute('id'); while (li.nextSibling) c.appendChild(li.nextSibling); c.prepend(li); ul.e.after(t, c); return; }
  }
  if (next) { box.insertBefore(t, next.e); return; }
  const brk = last && last.e.classList.contains('brk') ? last : null;
  if (brk) box.insertBefore(t, brk.e); else if (last) last.e.after(t); else box.appendChild(t);
  if (!t.nextElementSibling) { const p = document.createElement('p'); p.innerHTML = '<br>'; t.after(p); }
  const end = brk ? list[list.indexOf(brk) - 1] ?? brk : last, fy = end ? (y - end.bottom) / zf : 0;
  if (fy > 4) { st.marginTop = px(fy); setFloat(fy); t.dataset.fx = 'wide'; }
}
/** Nắm ô vuông góc bảng: kéo bảng tới chỗ bất kỳ trong trang (khung nét đứt đi theo chuột, tới mép màn hình thì tài liệu tự cuộn). Bảng nằm trong ô của
    bảng khác chỉ dời ngang. Esc: bỏ. */
export function beginTableMove(t: HTMLTableElement, x0: number, y0: number, zf: number, o: { host?: HTMLElement | null; onEnd?: (moved: boolean) => void } = {}) {
  const tr = t.getBoundingClientRect(), pb = pageBox(t), nested = !!t.parentElement?.closest('td,th'), ml0 = parseFloat(getComputedStyle(t).marginLeft) || 0;
  const top0 = rowsOf(t).find((r) => r.getBoundingClientRect().height > 0)?.getBoundingClientRect().top ?? tr.top, host = o.host ?? null;
  let ghost: HTMLElement | null = null, x = x0, y = y0, timer = 0;
  const draw = () => { if (ghost) { ghost.style.left = tr.left + x - x0 + 'px'; ghost.style.top = (nested ? top0 : top0 + y - y0) + 'px'; } };
  const roll = () => { if (!host || nested) return; const h = host.getBoundingClientRect(), d = y < h.top + 28 ? y - h.top - 28 : y > h.bottom - 28 ? y - h.bottom + 28 : 0; if (d) host.scrollTop += Math.max(-24, Math.min(24, d / 2)); };
  const mm = (ev: MouseEvent) => {
    ev.preventDefault(); x = ev.clientX; y = ev.clientY;
    if (!ghost) {
      if (Math.abs(x - x0) < 3 && Math.abs(y - y0) < 3) return;
      ghost = document.createElement('div'); ghost.className = 'tt-ghost'; ghost.style.width = tr.width + 'px'; ghost.style.height = Math.min(tr.height, innerHeight) + 'px'; document.body.appendChild(ghost); timer = window.setInterval(roll, 30);
    }
    draw();
  };
  const stop = () => { window.removeEventListener('mousemove', mm, true); window.removeEventListener('mouseup', up, true); window.removeEventListener('keydown', key, true); clearInterval(timer); ghost?.remove(); };
  const key = (ev: KeyboardEvent) => { if (ev.key === 'Escape' && ghost) { ev.preventDefault(); ev.stopPropagation(); stop(); ghost = null; o.onEnd?.(true); } };
  const up = () => {
    const go = !!ghost; stop(); if (!go) { o.onEnd?.(false); return; }
   
    const keep = host?.scrollTop ?? 0;
    if (nested) { const room = pb ? [(pb.left - tr.left) / zf, (pb.right - tr.right) / zf] : [-1e5, 1e5]; t.style.marginLeft = Math.round((ml0 + Math.max(room[0], Math.min(room[1], (x - x0) / zf))) * 100) / 100 + 'px'; t.style.marginRight = ''; }
    else placeTable(t, tr.left + x - x0, top0 + y - y0, zf);
    if (host) host.scrollTop = keep;
    o.onEnd?.(true);
  };
  window.addEventListener('mousemove', mm, true); window.addEventListener('mouseup', up, true); window.addEventListener('keydown', key, true);
}

/* ---------- lớp phủ tương tác ---------- */
type Geo = { el: HTMLTableElement; x: number; y: number; w: number; h: number; cols: number[]; lo: number[]; hi: number[]; rows: number[]; /** mép dưới của từng hàng: hàng cuối trang có đáy ở trang này, đỉnh hàng kế ở trang sau */ ends: number[] };

export function TableTools(p: { host: HTMLElement | null; zoom: number; onChange: () => void; disabled?: boolean; /** bấm (không kéo) vào đường kẻ */ onLine?: (x: number, y: number) => void }) {
  const [g, setG] = useState<Geo | null>(null);
  const drag = useRef<null | { kind: 'col' | 'row' | 'move' | 'size'; i: number; startX: number; startY: number; widths: number[]; tw: number; th: number }>(null);
  const anchor = useRef<{ kind: 'row' | 'col'; i: number } | null>(null);

  const lastY = useRef(0); // độ cao con trỏ: tay nắm cột đặt theo trang của hàng đang trỏ (lề đối xứng)
  const lastX = useRef(0);
  const measure = (t: HTMLTableElement): Geo | null => {
    const host = p.host;
    if (!host) return null;
    const hr = host.getBoundingClientRect();
    const ox = hr.left - host.scrollLeft, oy = hr.top - host.scrollTop;
    const r = t.getBoundingClientRect();
    const all = rowsOf(t);
    if (!all.length || !all[0].cells.length) return null;
    const boxes = all.map((row) => row.getBoundingClientRect()), tops = boxes.map((q) => q.top), at = rowAt(all, lastY.current);
    const ln = colLines(t, at), cols = ln.xs.map((x) => x - ox);
    const rows = tops.map((y) => y - oy);
    rows.push(r.bottom - oy);
    const ends = boxes.map((q, i) => (i < all.length - 1 && Math.abs(q.bottom - boxes[i + 1].top) < 3 ? rows[i + 1] : q.bottom - oy));
    return { el: t, x: r.left - ox + rowShift(at) * (r.width / (t.offsetWidth || 1) || 1), y: r.top - oy, w: r.width, h: r.height, cols, lo: ln.lo, hi: ln.hi, rows, ends };
  };

  useEffect(() => {
    const host = p.host;
    if (!host || p.disabled) { setG(null); return; }
    let raf = 0;
    const move = (e: MouseEvent) => {
      if (drag.current) return;
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => {
        if (host.querySelector('.po-live')) return; // vừa kéo xong bảng dài, đang chờ dàn trang: đừng đo cả bảng
        const tables = Array.from(host.querySelectorAll<HTMLTableElement>('.ed table'));
        const hit = tables.find((t) => {
          const r = t.getBoundingClientRect();
          if (e.clientY < r.top - 34 || e.clientY > r.bottom + 16) return false;
          const d = rowShift(rowAt(rowsOf(t), e.clientY)) * (r.width / (t.offsetWidth || 1) || 1);
          return e.clientX >= r.left + d - 34 && e.clientX <= r.right + d + 16;
        });
        lastY.current = e.clientY; lastX.current = e.clientX;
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

  // bảng đổi cỡ khi chuột đứng yên (gõ thêm dòng, đổi độ rộng trong hộp Thuộc tính): tay nắm kéo hàng/cột theo ngay, không nằm lại chỗ cũ
  const gEl = g?.el ?? null;
  useEffect(() => {
    if (!gEl || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => { if (!drag.current && !gEl.classList.contains('po-drag')) setG((v) => (v && v.el === gEl && gEl.isConnected ? measure(gEl) : v)); });
    ro.observe(gEl);
    return () => ro.disconnect();
  }, [gEl]);

  useFollow(p.host, () => [gEl], () => { if (!drag.current && gEl && !gEl.classList.contains('po-drag')) setG((v) => (v && v.el === gEl && gEl.isConnected ? measure(gEl) : v)); }, !!gEl);

  // bảng cả nghìn hàng: chỉ dựng tay nắm của các hàng quanh vùng đang xem, cuộn đi xa thì dựng tiếp
  const [win, setWin] = useState(0);
  useEffect(() => {
    const host = p.host; if (!host || !gEl) return;
    setWin(host.scrollTop);
    const on = () => setWin((v) => (Math.abs(host.scrollTop - v) > host.clientHeight * 0.4 ? host.scrollTop : v));
    host.addEventListener('scroll', on, { passive: true });
    return () => host.removeEventListener('scroll', on);
  }, [p.host, gEl]);

  if (!g || !g.el.isConnected) return null;
  const hh = p.host?.clientHeight ?? 0, seen = (y: number, y2 = y) => y2 > win - hh && y < win + hh * 2;
  const refresh = () => {
    p.onChange();
    const show = () => { if (g.el.classList.contains('po-drag')) requestAnimationFrame(show); else setG(g.el.isConnected ? measure(g.el) : null); }; // bảng dài: chờ dàn trang xong
    requestAnimationFrame(show);
  };
  const zf = p.zoom / 100;
  /* chỉ hiện tay nắm ở chỗ có đường kẻ thật: trong lòng ô gộp (hoặc ô cạnh ô đã tách) thì để bấm đặt con trỏ như thường */
  const hv = (() => {
    if (drag.current) return null;
    const { grid, pos } = gridOf(g.el), row = rowsOf(g.el).indexOf(rowAt(rowsOf(g.el), lastY.current)), line = grid[row]; if (!line) return null;
    const cell = [...new Set(line)].find((c) => { const q = c?.getBoundingClientRect(); return !!q && lastX.current >= q.left && lastX.current <= q.right; });
    return { grid, row, col: cell ? pos.get(cell)!.c0 : -1 };
  })();
  const colEdge = (k: number) => { if (!hv || k === 0 || k === g.cols.length - 1) return true; const l = hv.grid[hv.row]; for (let i = g.lo[k]; i <= g.hi[k]; i++) if (l[i - 1] !== l[i]) return true; return false; };
  const rowEdge = (k: number) => !hv || hv.col < 0 || k >= hv.grid.length - 1 || hv.grid[k][hv.col] !== hv.grid[k + 1][hv.col];

  const startColDrag = (i: number, e: React.MouseEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const t = g.el;
    drag.current = { kind: 'col', i, startX: e.clientX, startY: e.clientY, widths: [], tw: g.w / zf, th: g.h / zf };
    beginColDrag(t, i, e.clientX, zf, {
      shift: e.shiftKey,
      onMove: (d) => setG((v) => { if (!v || !d.xs) return measure(t); const ox = p.host!.getBoundingClientRect().left - p.host!.scrollLeft, cols = d.xs.map((x) => x - ox); return { ...v, x: cols[0], w: cols[cols.length - 1] - cols[0], cols, rows: [], ends: [] }; }),
      onEnd: (ch) => { drag.current = null; if (ch) refresh(); else { setG(measure(t)); p.onLine?.(e.clientX, e.clientY); } },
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
      onMove: (_h, y) => setG((v) => { if (!v || y === undefined) return measure(t); const ends = v.ends.map(() => NaN); ends[k] = y - p.host!.getBoundingClientRect().top + p.host!.scrollTop; return { ...v, rows: v.rows.map(() => NaN), ends }; }),
      onEnd: (ch) => { drag.current = null; if (ch) refresh(); else { setG(measure(t)); p.onLine?.(e.clientX, e.clientY); } },
    });
  };
  const startMove = (e: React.MouseEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const t = g.el;
    drag.current = { kind: 'move', i: 0, startX: e.clientX, startY: e.clientY, widths: [], tw: g.w / zf, th: g.h / zf };
    beginTableMove(t, e.clientX, e.clientY, zf, {
      host: p.host, onEnd: (moved) => { drag.current = null; if (moved) refresh(); else selectTable(t); },
    });
  };
  const startSizeDrag = (e: React.MouseEvent) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const t = g.el;
    drag.current = { kind: 'size', i: 0, startX: e.clientX, startY: e.clientY, widths: [], tw: g.w / zf, th: g.h / zf };
    beginSizeDrag(t, e.clientX, e.clientY, zf, {
      onMove: (folded) => setG((v) => { if (!v || !folded) return measure(t); const q = liveOf(t).getBoundingClientRect(), h = p.host!.getBoundingClientRect(), x = q.left - h.left + p.host!.scrollLeft; return { ...v, x, y: q.top - h.top + p.host!.scrollTop, w: q.width, h: q.height, cols: v.cols.map((c) => x + ((c - v.x) * q.width) / v.w), rows: [], ends: [] }; }),
      onEnd: (ch) => { drag.current = null; if (ch) refresh(); else setG(measure(t)); },
    });
  };
  /** Chọn cột/hàng như Word: bấm mép trên cột (mép trái hàng); kéo ngang/dọc để chọn nhiều; Shift để nối vùng.
      Tự giữ thao tác kéo để trình duyệt không kéo vùng chọn chữ lan ra cả bảng. */
  const pickLine = (kind: 'row' | 'col', i: number, e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const right = e.button === 2;
    const own = right ? new Set((kind === 'row' ? gridOf(g.el).grid[i] : gridOf(g.el).grid.map((x) => x[g.lo[i]])) ?? []) : null;
    if (right && selectedCells(g.el).some((c) => own!.has(c))) return; // chuột phải trên vùng đã chọn: giữ vùng chọn cho menu; bấm ở hàng, cột khác thì chọn hàng, cột đó
    const a = e.shiftKey && anchor.current?.kind === kind ? anchor.current.i : i;
    if (!e.shiftKey) anchor.current = { kind, i };
    const pick = (b: number) => (kind === 'col' ? selectCol(g.el, g.hi[Math.min(a, b)], g.lo[Math.max(a, b) + 1] - 1) : selectRow(g.el, a, b));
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
      <button className="tt-handle" style={{ left: g.x - 18, top: g.y - 18 }} title="Bấm để chọn cả bảng; giữ và kéo để đưa bảng tới chỗ khác trong trang" onMouseDown={startMove}>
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
      {g.rows.slice(0, -1).map((y, i) => !seen(y, g.rows[i + 1]) ? null : (
        <div key={'rs' + i} className="tt-rowsel" style={{ left: g.x - 12, top: y, width: 11, height: g.rows[i + 1] - y }} title="Chọn hàng (kéo để chọn nhiều hàng, Shift: nối vùng chọn)" onMouseDown={(e) => pickLine('row', i, e)} />
      ))}
      {/* dấu + chèn cột: rê chuột lên đầu đường kẻ dọc (như Word) */}
      {g.cols.map((x, i) => (
        <div key={'pc' + i} className="tt-plus-wrap col" style={{ left: x - 8, top: g.y - 32, height: 32, ['--len' as string]: g.h + 16 + 'px' }}>
          <button className="tt-plus" title={i === g.cols.length - 1 ? 'Chèn cột vào cuối' : i === 0 ? 'Chèn cột vào đầu' : 'Chèn cột tại đây'} onMouseDown={(e) => e.preventDefault()} onClick={() => { insertColAt(g.el, g.lo[i]); refresh(); }}>{plusSvg}</button>
          <i className="tt-hot" />
        </div>
      ))}
      {/* dấu + chèn hàng: rê chuột vào đầu đường kẻ ngang */}
      {g.rows.map((y, i) => !seen(y) ? null : (
        <div key={'pr' + i} className="tt-plus-wrap row" style={{ left: g.x - 32, top: y - 8, width: 32, ['--len' as string]: g.w + 16 + 'px' }}>
          <button className="tt-plus" title={i === g.rows.length - 1 ? 'Chèn hàng vào cuối' : i === 0 ? 'Chèn hàng vào đầu' : 'Chèn hàng tại đây'} onMouseDown={(e) => e.preventDefault()} onClick={() => { insertRowAt(g.el, i); refresh(); }}>{plusSvg}</button>
          <i className="tt-hot" />
        </div>
      ))}
      {/* kéo đường kẻ hàng (chiều cao tối thiểu của hàng) */}
      {g.ends.map((y, k) => !seen(y) || !rowEdge(k) ? null : (
        <div key={'rr' + k} className="tt-rowresize" style={{ left: g.x + 4, top: y - 3, width: Math.max(0, g.w - 8) }} title="Kéo để đổi chiều cao hàng" onMouseDown={(e) => startRowDrag(k, e)} />
      ))}
      {/* kéo đường kẻ cột và hai cạnh bảng (được tràn ra ngoài lề như Word; giữ Shift: chỉ đổi cột bên trái) */}
      {g.cols.map((x, k) => !colEdge(k) ? null : (
        <div key={'cr' + k} className={'tt-colresize' + (k === 0 ? ' edge-l' : k === g.cols.length - 1 ? ' edge-r' : '')} style={{ left: x - 3, top: g.y, height: g.h }} title={k === 0 ? 'Kéo cạnh trái bảng (được kéo ra ngoài lề)' : k === g.cols.length - 1 ? 'Kéo cạnh phải bảng (được kéo ra ngoài lề)' : 'Kéo để đổi độ rộng cột (Shift: chỉ đổi cột bên trái)'} onMouseDown={(e) => startColDrag(k, e)} />
      ))}
    </div>
  );
}
