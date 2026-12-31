/* =====================================================================
   Chọn ô bảng như Word (góp ý 23/12/2026):
   - kéo chuột từ ô này sang ô khác, Shift+bấm, Shift+mũi tên → chọn TRỌN các ô (td.tsel), không bôi đen riêng phần chữ
   - bấm dải mép trái bên trong ô → chọn ô đó; bấm đúp → chọn cả hàng
   - vùng bôi đen đi từ ngoài bảng vào bảng (hoặc phủ cả bảng) → tô trọn các hàng nó chạm tới (data-rsel, chỉ để hiển thị)
   ===================================================================== */
import { gridWidths, clearCellSel, colCount, gridOf, deleteCols, deleteRows, insertColAt, insertRowAt, markCells, rowsOf, selectedCells } from './TableTools';

type Cell = HTMLTableCellElement;
const elOf = (n: Node | null) => (n ? (n.nodeType === 1 ? (n as HTMLElement) : n.parentElement) : null);
const cellOf = (n: Node | null) => elOf(n)?.closest<Cell>('td, th') ?? null;
const tableOf = (c: Element) => c.closest('table') as HTMLTableElement;

/** Hai ô cùng thuộc một bảng (bảng trong cùng chứa cả hai chỗ); null khi cùng một ô hoặc không chung bảng */
export function cellPair(a: Node | null, b: Node | null): [Cell, Cell] | null {
  for (let x = cellOf(a); x; x = cellOf(tableOf(x).parentElement)) {
    const t = tableOf(x);
    let y = cellOf(b);
    while (y && tableOf(y) !== t) y = cellOf(tableOf(y).parentElement);
    if (y) return x === y ? null : [x, y];
  }
  return null;
}

/** Các ô trong hình chữ nhật có hai góc là a và b; ô gộp nằm vắt ra ngoài thì nới vùng cho trọn ô (như Word) */
export function cellRect(a: Cell, b: Cell): Cell[] {
  const { pos } = gridOf(tableOf(a));
  const pa = pos.get(a), pb = pos.get(b);
  if (!pa || !pb) return [a];
  const q = { r0: Math.min(pa.r0, pb.r0), r1: Math.max(pa.r1, pb.r1), c0: Math.min(pa.c0, pb.c0), c1: Math.max(pa.c1, pb.c1) };
  const hit = (p: typeof q) => p.r0 <= q.r1 && p.r1 >= q.r0 && p.c0 <= q.c1 && p.c1 >= q.c0;
  for (let grew = true; grew;) {
    grew = false;
    for (const p of pos.values()) {
      if (!hit(p) || (p.r0 >= q.r0 && p.r1 <= q.r1 && p.c0 >= q.c0 && p.c1 <= q.c1)) continue;
      q.r0 = Math.min(q.r0, p.r0); q.r1 = Math.max(q.r1, p.r1); q.c0 = Math.min(q.c0, p.c0); q.c1 = Math.max(q.c1, p.c1);
      grew = true;
    }
  }
  return [...pos].filter(([, p]) => hit(p)).map(([c]) => c);
}

/** Ô kề ô c theo phím mũi tên */
export function stepCell(c: Cell, key: string): Cell | null {
  const { grid, pos } = gridOf(tableOf(c));
  const p = pos.get(c); if (!p) return null;
  if (key === 'ArrowLeft') return grid[p.r0]?.[p.c0 - 1] ?? null;
  if (key === 'ArrowRight') return grid[p.r0]?.[p.c1 + 1] ?? null;
  if (key === 'ArrowUp') return grid[p.r0 - 1]?.[p.c0] ?? null;
  if (key === 'ArrowDown') return grid[p.r1 + 1]?.[p.c0] ?? null;
  return null;
}

/** Xóa chữ trong ô, giữ đoạn đầu cùng định dạng của nó (Word: Delete chỉ xóa nội dung) */
export function clearCell(c: Cell) {
  const p0 = c.querySelector<HTMLElement>(':scope > p, :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6');
  if (p0) { p0.innerHTML = '<br>'; c.replaceChildren(p0); } else c.innerHTML = '<br>';
}

/** Vùng ô đang chọn phủ trọn các hàng / trọn các cột nào của bảng */
export function wholeLines(cells: Cell[]): 'row' | 'col' | null {
  if (!cells.length) return null;
  const { grid, pos } = gridOf(tableOf(cells[0]));
  const set = new Set(cells);
  const rows = new Set<number>(), cols = new Set<number>();
  for (const c of cells) { const p = pos.get(c); if (!p) return null; for (let r = p.r0; r <= p.r1; r++) rows.add(r); for (let k = p.c0; k <= p.c1; k++) cols.add(k); }
  if ([...rows].every((r) => (grid[r] ?? []).every((x) => set.has(x)))) return 'row';
  if (grid.every((g) => [...cols].every((k) => !g[k] || set.has(g[k])))) return 'col';
  return null;
}

/** Cắt các ô đang chọn như Word: trọn bảng thì mất cả bảng, trọn hàng/cột thì mất hàng/cột đó; một phần bảng thì chỉ mất nội dung (trả về null).
 *  Trả về chỗ đặt con trỏ sau khi cắt. */
export function cutLines(cells: Cell[]): HTMLElement | null {
  const kind = wholeLines(cells); if (!kind) return null;
  const t = tableOf(cells[0]), { pos } = gridOf(t), ps = cells.map((c) => pos.get(c)!);
  if (rowsOf(t).every((r) => Array.from(r.cells).every((c) => cells.includes(c)))) {
    let nx = t.nextElementSibling as HTMLElement | null;
    if (!nx || !/^(P|H[1-6]|UL|OL)$/.test(nx.tagName)) { const p = document.createElement('p'); p.innerHTML = '<br>'; t.after(p); nx = p; } // sau bảng luôn có một đoạn để đặt con trỏ
    t.remove(); return nx;
  }
  const lo = Math.min(...ps.map((p) => (kind === 'row' ? p.r0 : p.c0))), hi = Math.max(...ps.map((p) => (kind === 'row' ? p.r1 : p.c1)));
  const idx = Array.from({ length: hi - lo + 1 }, (_, i) => lo + i).filter((i) => ps.some((p) => (kind === 'row' ? p.r0 <= i && p.r1 >= i : p.c0 <= i && p.c1 >= i)));
  if (kind === 'row') deleteRows(t, idx); else deleteCols(t, idx);
  if (!t.isConnected) return null;
  const g = gridOf(t).grid, at = kind === 'row' ? g[Math.min(lo, g.length - 1)]?.find((c) => !!c) : g[0]?.[Math.min(lo, g[0].length - 1)];
  return at ? at.querySelector<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li') ?? at : null;
}
/** Bảng chỉ gồm các ô đang chọn, để sao chép (HTML giữ định dạng ô; chữ thuần: cột cách bằng Tab, hàng xuống dòng) */
export function cellsToClip(cells: Cell[], cut = false): { html: string; text: string } {
  const src = tableOf(cells[0]), all = rowsOf(src).every((r) => Array.from(r.cells).every((c) => cells.includes(c)));
  const t = src.cloneNode(false) as HTMLTableElement;
  // giữ mọi thuộc tính của bảng (lề ô, kiểu bảng, bảng nổi, văn bản thay thế…), trừ mã nối với XML gốc của chính bảng đó
  const DROP = /^(data-ox\w*|data-rsel|data-push|data-omt|data-zz|id)$/;
  for (const a of Array.from(t.attributes)) if (DROP.test(a.name)) t.removeAttribute(a.name);
  if (src.dataset.push) t.style.marginTop = src.dataset.omt ?? '';
  if (!all) { for (const k of ['margin', 'float', 'shape-outside', 'width', 'table-layout']) t.style.removeProperty(k); delete t.dataset.float; delete t.dataset.tpx; delete t.dataset.fy; delete t.dataset.indb; }
  const wl = wholeLines(cells); t.dataset.poCells = wl === 'row' ? 'rows' : wl === 'col' && cut ? 'cols' : 'part'; // cách dán vào bảng khác (pasteCells)
  // lưới cột: chép cả bảng thì y như bảng gốc; một phần thì theo bề rộng đang hiện
  const g0 = src.querySelector(':scope > colgroup'), wsAll = gridWidths(src), ps = gridOf(src).pos;
  if (all && g0) t.appendChild(g0.cloneNode(true));
  else {
    const b = cells.map((c) => ps.get(c)).filter((x) => !!x), c0 = Math.min(...b.map((x) => x!.c0)), c1 = Math.max(...b.map((x) => x!.c1));
    const ws = wsAll.slice(c0, c1 + 1), cg = t.appendChild(document.createElement('colgroup'));
    ws.forEach((w) => { const c = document.createElement('col'); c.style.width = Math.round(w * 75) / 100 + 'pt'; cg.appendChild(c); });
    if (!all) { t.style.width = Math.round(ws.reduce((x, y) => x + y, 0) * 75) / 100 + 'pt'; t.style.tableLayout = 'fixed'; }
  }
  const tb = t.appendChild(document.createElement('tbody'));
  const lines: string[] = [];
  for (const row of rowsOf(src)) {
    const cs = Array.from(row.cells).filter((c) => cells.includes(c));
    if (!cs.length) continue;
    const tr = tb.appendChild(row.cloneNode(false) as HTMLTableRowElement);
    for (const a of Array.from(tr.attributes)) if (DROP.test(a.name)) tr.removeAttribute(a.name);
    for (const c of cs) {
      const st = getComputedStyle(c);
      const n = c.cloneNode(true) as HTMLElement;
      n.classList.remove('tsel'); if (!n.className) n.removeAttribute('class');
      n.querySelectorAll('.pg-gap').forEach((x) => x.remove());
      n.querySelectorAll<HTMLElement>('[data-push]').forEach((x) => { x.style.marginTop = x.dataset.omt ?? ''; delete x.dataset.push; delete x.dataset.omt; });
      [n, ...Array.from(n.querySelectorAll('*'))].forEach((x) => { for (const a of Array.from(x.attributes)) if (/^data-(ox\w*|rsel)$/.test(a.name)) x.removeAttribute(a.name); });
      delete n.dataset.pgva;
      if (!n.style.width) n.style.width = Math.round(c.offsetWidth * 75) / 100 + 'pt';
      if (cssShown(st.backgroundColor)) n.style.backgroundColor = st.backgroundColor;
      for (const sd of ['top', 'right', 'bottom', 'left']) n.style.setProperty(`border-${sd}`, st.getPropertyValue(`border-${sd}`));
      tr.appendChild(n);
    }
    lines.push(cs.map((c) => (c.innerText ?? c.textContent ?? '').replace(/\s*\n\s*/g, ' ').trim()).join('\t'));
  }
  return { html: t.outerHTML, text: lines.join('\n') };
}
const cssShown = (c: string) => !!c && c !== 'transparent' && !/^rgba\(.*,\s*0\)$/.test(c);

/** Ô được tô khi vùng bôi đen chữ đi qua ranh giới bảng (các hàng mang data-rsel) */
export const rowSelCells = (root: ParentNode): Cell[] => Array.from(root.querySelectorAll<Cell>('table[data-rsel] > * > tr > :is(td, th), tr[data-rsel] > :is(td, th)'))
  .filter((c) => !c.classList.contains('pg-gap') && !c.parentElement!.classList.contains('pg-gap'));

/** Đánh dấu các hàng mà vùng bôi đen chữ (có một đầu ở ngoài bảng) chạm tới */
export function syncRowSel(root: HTMLElement | null) {
  if (!root) return;
  const s = window.getSelection();
  const want = new Set<Element>();
  if (s?.rangeCount && !s.isCollapsed && root.contains(s.anchorNode) && root.contains(s.focusNode)) {
    const r = s.getRangeAt(0);
    const near = elOf(r.commonAncestorContainer);
    if (near && !near.closest('td, th, tr, tbody, thead, table') || near?.matches('td, th')) {
      for (const t of Array.from(near.querySelectorAll<HTMLTableElement>('table'))) {
        if (!r.intersectsNode(t) || t.parentElement?.closest('[data-rsel]') || [...want].some((w) => w.contains(t))) continue;
        const a = t.contains(r.startContainer), b = t.contains(r.endContainer);
        if (!a && !b) { want.add(t); continue; }
        for (const row of rowsOf(t)) if (r.intersectsNode(row)) want.add(row);
      }
    }
  }
  root.querySelectorAll('[data-rsel]').forEach((x) => { if (!want.has(x)) x.removeAttribute('data-rsel'); });
  want.forEach((x) => { if (!x.hasAttribute('data-rsel')) x.setAttribute('data-rsel', ''); });
}

type Opts = {
  /** vùng soạn thảo chứa nút n (null: không phải chỗ sửa được) */
  editorOf: (n: Node | null) => HTMLElement | null;
  /** đang ở chế độ không chọn ô (xem trước khi in, vẽ bảng…) */
  off: () => boolean;
};

/** Gắn thao tác chọn ô bằng chuột và bàn phím vào vùng cuộn của Writer */
export function installCellSelect(host: HTMLElement, o: Opts): () => void {
  /** hai góc của vùng ô đang chọn (để Shift+mũi tên, Shift+bấm nối tiếp) */
  let from: Cell | null = null, to: Cell | null = null;
  let drag: { start: Cell; on: boolean; whole: boolean } | null = null;

  const live = (cells: Cell[]) => {
    const want = new Set(cells);
    selectedCells().forEach((c) => { if (!want.has(c)) c.classList.remove('tsel'); });
    cells.forEach((c) => { if (!c.classList.contains('tsel')) c.classList.add('tsel'); });
  };
  const pick = (a: Cell, b: Cell) => { from = a; to = b; markCells(cellRect(a, b)); };
  /** góc của vùng đang chọn; chọn bằng nút hàng/cột thì lấy ô đầu và ô cuối */
  const ends = (): [Cell, Cell] | null => {
    const s = selectedCells(); if (!s.length) return null;
    return from && to && s.includes(from) && s.includes(to) ? [from, to] : [s[0], s[s.length - 1]];
  };
  /** con trỏ đang ở dải mép trái bên trong ô (Word: mũi tên đen chọn ô) */
  const edgeCell = (e: MouseEvent): Cell | null => {
    const c = cellOf(e.target as Node);
    if (!c || !o.editorOf(c) || c.closest('.pg-gap, .toc')) return null;
    const z = c.offsetWidth ? c.getBoundingClientRect().width / c.offsetWidth : 1;
    const dx = (e.clientX - c.getBoundingClientRect().left) / z, pad = parseFloat(getComputedStyle(c).paddingLeft) || 0;
    return pad >= 4 && dx >= 0 && dx < pad - 1 ? c : null;
  };
  /** ô của bảng dưới con trỏ chuột; ra ngoài mép trái/phải bảng thì lấy ô gần nhất cùng hàng */
  const under = (e: MouseEvent): Node | null => {
    const at = (x: number, y: number) => document.elementsFromPoint(x, y).find((n) => { const c = cellOf(n); return !!c && !!o.editorOf(c) && !c.closest('.pg-gap'); }) ?? null;
    const hit = at(e.clientX, e.clientY); if (hit) return hit;
    let t = tableOf(drag!.start);
    for (let up = t.parentElement?.closest('table'); up; up = up.parentElement?.closest('table')) t = up as HTMLTableElement;
    const r = t.getBoundingClientRect();
    if (e.clientY < r.top || e.clientY > r.bottom) return null;
    return at(Math.min(Math.max(e.clientX, r.left + 3), r.right - 3), e.clientY);
  };

  const down = (e: MouseEvent) => {
    drag = null;
    const t = e.target as HTMLElement;
    if (e.button !== 0 || e.ctrlKey || e.metaKey || e.altKey || o.off() || !o.editorOf(t) || t.closest('img, .chart, .obj-layer, .wsh, .tt-layer, a[href]')) return;
    const c = cellOf(t); if (!c) return;
    if (e.shiftKey) {
      const a = ends()?.[0] ?? cellOf(window.getSelection()?.anchorNode ?? null);
      const pr = a && cellPair(a, c);
      if (pr) { e.preventDefault(); pick(pr[0], pr[1]); drag = { start: pr[0], on: true, whole: false }; } else clearCellSel();
      return;
    }
    const ec = edgeCell(e);
    if (ec) {
      e.preventDefault();
      if (e.detail >= 2) { const row = Array.from((ec.parentElement as HTMLTableRowElement).cells); pick(row[0], row[row.length - 1]); return; }
      pick(ec, ec);
    }
    drag = { start: c, on: !!ec, whole: !!ec };
  };
  const move = (e: MouseEvent) => {
    if (!drag) { host.classList.toggle('cell-edge', !e.buttons && !o.off() && !!edgeCell(e)); return; }
    if (!(e.buttons & 1)) { finish(); return; }
    if (!drag.start.isConnected) { drag = null; return; }
    const n = under(e);
    const pr = n && cellPair(drag.start, n);
    if (pr) { drag.on = true; from = pr[0]; to = pr[1]; live(cellRect(pr[0], pr[1])); }
    else if (drag.whole) { from = to = drag.start; live([drag.start]); }
    else if (drag.on) { drag.on = false; live([]); } // về lại ô đầu hoặc ra khỏi bảng: bôi đen chữ như thường
  };
  const finish = () => {
    const d = drag; drag = null;
    if (d?.on && from && to && from.isConnected && to.isConnected) pick(from, to); // thu vùng bôi đen chữ của trình duyệt, chỉ còn vùng ô
  };
  const key = (e: KeyboardEvent) => {
    if (o.off() || !o.editorOf(window.getSelection()?.anchorNode ?? null) || (e.target as HTMLElement | null)?.closest?.('.dlg, input, textarea, select')) return;
    const arrow = /^Arrow(Left|Right|Up|Down)$/.test(e.key), plain = !e.ctrlKey && !e.metaKey && !e.altKey;
    const cur = ends();
    if (cur) {
      if (arrow && e.shiftKey && plain) {
        e.preventDefault(); e.stopPropagation();
        const n = stepCell(cur[1], e.key); if (n) { pick(cur[0], n); n.scrollIntoView({ block: 'nearest', inline: 'nearest' }); }
      } else if (e.key === 'Escape' || e.key === 'Tab' || /^(Arrow|Home|End|Page)/.test(e.key) || e.key === 'Enter') clearCellSel();
      return;
    }
    if (arrow && e.shiftKey && !e.altKey) { // trình duyệt nối vùng bôi đen sang ô khác → chọn trọn hai ô
      setTimeout(() => { const s = window.getSelection(); if (!s || s.isCollapsed || !o.editorOf(s.anchorNode)) return; const pr = cellPair(s.anchorNode, s.focusNode); if (pr) pick(pr[0], stepCell(pr[0], e.key) ?? pr[1]); }, 0); // trình duyệt đi theo thứ tự ô trong hàng, Word đi theo hướng mũi tên
    }
  };
  /** gõ vào vùng soạn thì thôi chọn ô; gõ số vào hộp thoại, ô cỡ chữ trên thanh công cụ thì các ô vẫn đang chọn để nhận lệnh */
  const typing = (e: InputEvent) => { if (o.editorOf(e.target as Node) && /^insert(Text|CompositionText|Paragraph|LineBreak|FromPaste|FromDrop)$/.test(e.inputType) && e.isTrusted && selectedCells().length) clearCellSel(); };

  host.addEventListener('mousedown', down, true);
  window.addEventListener('mousemove', move, true);
  window.addEventListener('mouseup', finish, true);
  document.addEventListener('keydown', key, true);
  document.addEventListener('beforeinput', typing as EventListener, true);
  return () => {
    host.classList.remove('cell-edge');
    host.removeEventListener('mousedown', down, true);
    window.removeEventListener('mousemove', move, true);
    window.removeEventListener('mouseup', finish, true);
    document.removeEventListener('keydown', key, true);
    document.removeEventListener('beforeinput', typing as EventListener, true);
  };
}

/* ---------- dán vùng ô ---------- */
/** HTML ở bộ nhớ tạm có thể do trang web khác đặt vào: bỏ mã chạy được trước khi đưa thẳng vào tài liệu */
function stripActive(root: HTMLElement) {
  root.querySelectorAll('script, style, iframe, object, embed, link, meta, base, form').forEach((x) => x.remove());
  [root, ...Array.from(root.querySelectorAll('*'))].forEach((x) => {
    for (const a of Array.from(x.attributes)) if (/^on/i.test(a.name) || a.name === 'srcdoc' || (/^(href|src|action|xlink:href|formaction)$/i.test(a.name) && /^\s*(javascript|vbscript|data:text)/i.test(a.value))) x.removeAttribute(a.name);
  });
}
/** Dán cả bảng (hoặc vùng ô) chép từ P.Office vào chỗ con trỏ nằm NGOÀI bảng: chèn thẳng như một khối, giữ đúng lưới cột, lề ô, hàng tiêu đề,
 *  tùy chọn hàng (trình duyệt tự dán thì mất các thứ này). Trả về bảng vừa chèn; null = để dán như thường */
export function pasteTableBlock(src: HTMLTableElement, r: Range, ed: HTMLElement): HTMLTableElement | null {
  if (!src.dataset.poCells) return null;
  const at = elOf(r.startContainer); let b: HTMLElement | null = at && ed.contains(at) ? at as HTMLElement : null;
  while (b && b !== ed && b.parentElement !== ed) b = b.parentElement;
  if (!b || b === ed || !/^(P|H[1-6])$/.test(b.tagName)) return null;
  const t = document.importNode(src, true); delete t.dataset.poCells;
  if (!r.collapsed) r.deleteContents();
  if (!b.isConnected) return null;
  const blank = (n: Node) => !(n.textContent ?? '').replace(/[\s\u200b]/g, '') && !(n as Element).querySelector?.('img, .kobj, .eq, .chart, .fld, sup');
  const head = document.createRange(); head.setStart(b, 0); head.setEnd(r.startContainer, r.startOffset);
  const tail = document.createRange(); tail.setStart(r.startContainer, r.startOffset); tail.setEnd(b, b.childNodes.length);
  if (blank(head.cloneContents())) b.before(t);
  else {
    const p = b.cloneNode(false) as HTMLElement; ['id', 'data-ox', 'data-push', 'data-omt'].forEach((k) => p.removeAttribute(k));
    if (b.dataset.push) p.style.marginTop = b.dataset.omt ?? '';
    const rest = blank(tail.cloneContents()) ? null : tail.extractContents();
    if (rest) p.appendChild(rest); else p.innerHTML = '<br>';
    // con trỏ ở cuối đoạn: bảng nằm ngay sau đoạn, dùng luôn đoạn kế tiếp làm chỗ đặt con trỏ
    const nx = b.nextElementSibling;
    if (rest || !nx || !/^(P|H[1-6]|UL|OL)$/.test(nx.tagName)) b.after(t, p); else b.after(t);
  }
  return t;
}
/** Bảng duy nhất trong HTML ở bộ nhớ tạm (không kèm chữ ngoài bảng); null nếu không phải vùng ô */
export function clipTable(html: string): HTMLTableElement | null {
  const body = new DOMParser().parseFromString(html, 'text/html').body;
  const t = body.querySelector<HTMLTableElement>('table');
  if (!t) return null;
  stripActive(body);
  const rest = body.cloneNode(true) as HTMLElement;
  rest.querySelector('table')!.remove();
  rest.querySelectorAll('style, meta, link, script, title').forEach((x) => x.remove());
  return rest.textContent!.trim() || rest.querySelector('img, table') ? null : t;
}
/** Chép nội dung ô src sang ô dst (dán một mẩu chữ vào nhiều ô đang chọn), giữ nền và viền của ô nhận */
export function sameContent(dst: Cell, src: Cell) {
  dst.innerHTML = src.innerHTML;
  dst.querySelectorAll('*').forEach((x) => { for (const a of Array.from(x.attributes)) if (/^(id|data-ox\w*)$/.test(a.name)) x.removeAttribute(a.name); });
}
/** Chữ thuần nhiều dòng hoặc có Tab → bảng để dán vào các ô */
export function textTable(text: string): HTMLTableElement {
  const t = document.createElement('table'), tb = t.appendChild(document.createElement('tbody'));
  for (const l of text.replace(/\r/g, '').replace(/\n$/, '').split('\n')) { const tr = tb.appendChild(document.createElement('tr')); for (const v of l.split('\t')) { const p = tr.appendChild(document.createElement('td')).appendChild(document.createElement('p')); if (v) p.textContent = v; else p.innerHTML = '<br>'; } }
  return t;
}
const isBlank = (c: Cell) => !c.textContent!.trim() && !c.querySelector('img, table, .kobj, .chart, svg');
/** đưa nội dung, màu nền và căn dọc của ô nguồn vào ô đích; viền và độ rộng của bảng đích giữ nguyên */
function fillCell(dst: Cell, src: Cell) {
  dst.innerHTML = src.innerHTML.trim() || '<br>';
  dst.style.background = ''; dst.style.backgroundColor = src.style.backgroundColor;
  if (src.style.verticalAlign) dst.style.verticalAlign = src.style.verticalAlign;
}

/** Dán vùng ô src vào bảng đang chứa con trỏ/các ô đang chọn như Word. Trả về các ô vừa nhận nội dung; null = để dán như thường.
 *  - đang chọn nhiều ô: ghi đè từ ô góc trên trái; vùng chọn là bội số của vùng chép thì lặp lại cho kín
 *  - chỉ có con trỏ: chép trọn hàng → chèn thành hàng mới phía trên; chép một phần → ghi đè từ ô có con trỏ
 *  Dữ liệu đang có ở các ô nhận được THAY bằng dữ liệu mới, không ghép thêm.
 *  - thiếu hàng/cột thì bảng đích được thêm cho đủ */
export function pasteCells(src: HTMLTableElement, sel: Cell[], caret: Cell | null): Cell[] | null {
  const at = sel[0] ?? caret; if (!at) return null;
  const own = src.dataset.poCells; // chép từ P.Office: 'rows' = trọn hàng, 'part' = một phần
  const t = tableOf(at);
  const s = gridOf(src);
  const sr = s.grid.length, sc = Math.max(0, ...s.grid.map((g) => g.length));
  if (!sr || !sc) return null;
  if (!sel.length) {
    if (own === 'rows') {
      const n = colCount(t); if (sc > n) return null;
      const from = rowsOf(t).indexOf(at.parentElement as HTMLTableRowElement); if (from < 0) return null;
      const g = gridOf(t).grid[from]; // hàng nằm giữa một ô gộp dọc: chèn hàng sẽ cắt ô gộp → ghi đè thay vì chèn
      if (g.every((c) => c.parentElement === at.parentElement) && s.grid.every((r) => new Set(r).size === sc)) {
        const out: Cell[] = [];
        s.grid.forEach((r, i) => {
          const tr = insertRowAt(t, from + i, from + i);
          Array.from(tr.cells).forEach((c, k) => { delete c.dataset.hdr; if (r[k]) fillCell(c, r[k]); else c.innerHTML = '<br>'; out.push(c); });
        });
        return out;
      }
    }
    // cột vừa cắt ra: chèn thành cột mới bên trái ô có con trỏ, như Word
    if (own === 'cols' && sr === rowsOf(t).length) {
      const c0 = gridOf(t).pos.get(at)!.c0, out: Cell[] = [];
      if (gridOf(t).grid.every((g) => !g[c0] || g[c0] !== g[c0 - 1])) {
        for (let k = 0; k < sc; k++) insertColAt(t, c0 + k, c0 + k);
        const g = gridOf(t).grid; s.grid.forEach((r, i) => r.forEach((y, k) => { const x = g[i]?.[c0 + k]; if (x && !out.includes(x)) { fillCell(x, y); out.push(x); } }));
        return out;
      }
    }
    // chép từ chương trình khác (Word, Excel): bảng đích đủ hàng, đủ cột từ con trỏ thì ghi đè từng ô, thay dữ liệu đang có. Không đủ chỗ
    // (ô đang chứa cả một khối nội dung) thì chỉ ghi đè khi các ô còn trống, không thì dán như thường
    const p0 = gridOf(t).pos.get(at)!;
    if (!own && (p0.r0 + sr > rowsOf(t).length || p0.c0 + sc > colCount(t))) {
      const d = gridOf(t), p = p0;
      for (let r = 0; r < sr; r++) for (let c = 0; c < sc; c++) { const x = d.grid[p.r0 + r]?.[p.c0 + c]; if (x && !isBlank(x)) return null; }
    }
  }
  const d0 = gridOf(t);
  const box = (sel.length ? sel : [at]).map((c) => d0.pos.get(c)).filter((p) => !!p);
  if (!box.length) return null;
  const R0 = Math.min(...box.map((p) => p!.r0)), C0 = Math.min(...box.map((p) => p!.c0));
  const H = Math.max(...box.map((p) => p!.r1)) - R0 + 1, Wd = Math.max(...box.map((p) => p!.c1)) - C0 + 1;
  const tile = sel.length > 0 && H % sr === 0 && Wd % sc === 0;
  const nr = tile ? H : sr, nc = tile ? Wd : sc;
  while (rowsOf(t).length < R0 + nr) insertRowAt(t, rowsOf(t).length);
  for (let n = colCount(t); n < C0 + nc; n++) insertColAt(t, n);
  const d = gridOf(t);
  const done = new Set<Cell>(), used = new Set<string>();
  for (let r = 0; r < nr; r++) for (let c = 0; c < nc; c++) {
    const x = d.grid[R0 + r]?.[C0 + c], y = s.grid[r % sr]?.[c % sc];
    if (!x || !y || done.has(x)) continue;
    const yp = s.pos.get(y)!, key = `${r - (r % sr) + yp.r0},${c - (c % sc) + yp.c0}`;
    done.add(x);
    if (used.has(key)) { x.innerHTML = '<br>'; continue; } // phần còn lại của ô gộp ở vùng chép
    used.add(key); fillCell(x, y);
  }
  return [...done];
}

/** Các ô đang chọn thành từng vùng chữ: những ô nằm liền nhau trong tài liệu gộp một vùng (chọn cả bảng, trọn các hàng: một vùng; chọn một cột: mỗi ô
    một vùng). Bỏ vùng không có chữ. */
export function cellRuns(cells: HTMLTableCellElement[]): Range[] {
  const next = (c: HTMLTableCellElement): Element | null => {
    if (c.nextElementSibling) return c.nextElementSibling;
    let r = c.parentElement!.nextElementSibling; while (r && (r.classList.contains('pg-gap') || !r.firstElementChild)) r = r.nextElementSibling;
    return r?.firstElementChild ?? null;
  };
  const out: Range[] = [], live = cells.filter((c) => c.isConnected);
  for (let i = 0; i < live.length;) {
    let j = i, text = !!live[i].textContent!.trim();
    while (j + 1 < live.length && next(live[j]) === live[j + 1]) { j++; text ||= !!live[j].textContent!.trim(); }
    if (text) { const r = document.createRange(); r.setStart(live[i], 0); r.setEnd(live[j], live[j].childNodes.length); out.push(r); }
    i = j + 1;
  }
  return out;
}
