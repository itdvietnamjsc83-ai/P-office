/* Chuyển văn bản thành bảng / Chuyển bảng thành văn bản – theo cách Word cho Windows vận hành
 * (Chèn › Bảng › Chuyển văn bản thành bảng…; Bố cục bảng › Dữ liệu › Chuyển thành văn bản).
 * Chữ giữ nguyên định dạng ký tự (cắt bằng Range.cloneContents nên phông/đậm/màu đi theo). */
import { distributeCols, rowsOf } from './TableTools';

export type SepKind = 'para' | 'tab' | 'comma' | 'other';
export type Sep = { kind: SepKind; other?: string };
export type FitKind = 'fixed' | 'contents' | 'window';

const isTabEl = (n: Node) => n.nodeType === 1 && (n as Element).classList.contains('tabst');
const sepChar = (s: Sep) => (s.kind === 'comma' ? ',' : s.kind === 'other' ? (s.other || '-').slice(0, 1) : s.kind === 'tab' ? '\t' : '');

/** Các điểm cắt (đầu/cuối của từng dấu phân cách) trong một đoạn */
function cuts(block: HTMLElement, s: Sep): Range[] {
  const out: Range[] = [];
  const ch = sepChar(s);
  if (!ch) return out;
  const w = document.createTreeWalker(block, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) => (isTabEl(n) ? NodeFilter.FILTER_ACCEPT : n.nodeType === 3 ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP),
  });
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    if (isTabEl(n)) {
      if (s.kind !== 'tab') continue;
      const r = document.createRange(); r.selectNode(n); out.push(r);
      continue;
    }
    if (n.parentElement?.closest('.tabst')) continue; // chữ bên trong ô tab
    const t = n.textContent ?? '';
    for (let i = t.indexOf(ch); i >= 0; i = t.indexOf(ch, i + 1)) {
      const r = document.createRange(); r.setStart(n, i); r.setEnd(n, i + 1); out.push(r);
    }
  }
  return out;
}

/** Số ô (trường) trong một đoạn theo dấu phân cách */
export function fieldCount(block: HTMLElement, s: Sep) {
  return s.kind === 'para' ? 1 : cuts(block, s).length + 1;
}

/** Cắt một đoạn thành các trường (giữ định dạng ký tự) */
export function fieldsOf(block: HTMLElement, s: Sep): DocumentFragment[] {
  const cs = s.kind === 'para' ? [] : cuts(block, s);
  const out: DocumentFragment[] = [];
  let from: [Node, number] = [block, 0];
  const take = (endNode: Node, endOff: number) => {
    const r = document.createRange(); r.setStart(from[0], from[1]); r.setEnd(endNode, endOff);
    out.push(r.cloneContents());
  };
  for (const c of cs) {
    take(c.startContainer, c.startOffset);
    from = [c.endContainer, c.endOffset];
  }
  take(block, block.childNodes.length);
  return out;
}

/** Dò dấu phân cách như Word: có tab → Tab; mọi đoạn (từ 2 đoạn) đều có dấu phẩy → Dấu phẩy; còn lại → Đoạn văn */
export function detectSep(blocks: HTMLElement[]): Sep {
  if (blocks.some((b) => fieldCount(b, { kind: 'tab' }) > 1)) return { kind: 'tab' };
  // vừa chuyển bảng thành chữ bằng ký tự riêng (vd. |) thì chuyển ngược lại dùng đúng ký tự ấy
  const full = blocks.filter((b) => (b.textContent ?? '').trim());
  if (lastSep.ch && full.length && full.every((b) => fieldCount(b, { kind: 'other', other: lastSep.ch }) > 1)) return { kind: 'other', other: lastSep.ch };
  const withComma = blocks.filter((b) => fieldCount(b, { kind: 'comma' }) > 1).length;
  if (withComma && withComma === blocks.filter((b) => (b.textContent ?? '').trim()).length) return { kind: 'comma' };
  return { kind: 'para' };
}

const lastSep = { ch: '' };
export const rememberSep = (s: Sep) => { lastSep.ch = s.kind === 'other' ? sepChar(s) : ''; };
/** Số ô có sẵn ký tự phân cách trong nội dung: chuyển ngược lại thành bảng sẽ lệch cột */
export function cellsWithSep(t: HTMLTableElement, s: Sep): number {
  if (s.kind === 'para') return 0;
  return Array.from(t.rows).flatMap((r) => Array.from(r.cells)).filter((c) => !c.closest('.pg-gap') && fieldCount(c, s) > 1).length;
}

/** Số cột mặc định: nhiều trường nhất trong các đoạn (Đoạn văn → 1 cột) */
export function detectCols(blocks: HTMLElement[], s: Sep) {
  return s.kind === 'para' ? 1 : Math.max(1, ...blocks.map((b) => fieldCount(b, s)));
}

/** Số hàng sẽ tạo với số cột đã chọn (Word: đoạn có nhiều trường hơn số cột thì tràn sang hàng sau) */
export function rowCount(blocks: HTMLElement[], s: Sep, cols: number) {
  cols = Math.max(1, cols);
  if (s.kind === 'para') return Math.ceil(blocks.length / cols);
  return blocks.reduce((n, b) => n + Math.max(1, Math.ceil(fieldCount(b, s) / cols)), 0);
}

const isBlank = (f: DocumentFragment) => !(f.textContent ?? '').replace(/[​\s]/g, '') && !(f as unknown as Element).querySelector?.('img,svg,.shape');

/** Dựng bảng từ các đoạn (bảng kiểu Lưới thường như Table Grid của Word) */
export function buildTable(blocks: HTMLElement[], s: Sep, cols: number, fit: FitKind): HTMLTableElement {
  cols = Math.max(1, Math.min(63, cols)); // Word: tối đa 63 cột
  const cells: { frag: DocumentFragment; align?: string }[][] = [];
  if (s.kind === 'para') {
    const all = blocks.map((b) => ({ frag: fieldsOf(b, s)[0], align: b.style.textAlign || undefined }));
    for (let i = 0; i < all.length; i += cols) cells.push(all.slice(i, i + cols));
  } else {
    for (const b of blocks) {
      const fs = fieldsOf(b, s).map((frag) => ({ frag, align: b.style.textAlign || undefined }));
      for (let i = 0; i < fs.length; i += cols) cells.push(fs.slice(i, i + cols));
      if (!fs.length) cells.push([]);
    }
  }
  const t = document.createElement('table');
  t.className = 'tbl t-grid';
  const tb = document.createElement('tbody');
  for (const row of cells) {
    const tr = document.createElement('tr');
    for (let c = 0; c < cols; c++) {
      const td = document.createElement('td');
      const x = row[c];
      if (x && !isBlank(x.frag)) td.appendChild(x.frag); else td.innerHTML = '<br>';
      if (x?.align && x.align !== 'left' && x.align !== 'start') td.style.textAlign = x.align;
      tr.appendChild(td);
    }
    tb.appendChild(tr);
  }
  t.appendChild(tb);
  applyFit(t, fit);
  return t;
}

/** Hành vi Tự khớp: Độ rộng cột cố định (Tự động = chia đều theo bề ngang trang), theo nội dung, theo cửa sổ */
export function applyFit(t: HTMLTableElement, fit: FitKind) {
  t.querySelector(':scope > colgroup')?.remove();
  if (fit === 'fixed') { distributeCols(t); return; }
  t.style.tableLayout = '';
  t.style.width = fit === 'contents' ? 'auto' : '100%';
}

/** Thay các đoạn bằng bảng; đoạn là mục danh sách thì tách danh sách như Word. Trả về bảng đã chèn. */
export function replaceBlocks(blocks: HTMLElement[], t: HTMLTableElement): HTMLTableElement {
  const first = blocks[0];
  let anchor: Node = first;
  if (first.tagName === 'LI' && first.parentElement && /^(UL|OL)$/.test(first.parentElement.tagName)) {
    const list = first.parentElement;
    if (first.previousElementSibling) {
      // tách danh sách: phần từ mục đầu trở đi sang danh sách mới ngay sau
      const tail = list.cloneNode(false) as HTMLElement;
      let x: Element | null = first;
      while (x) { const nx: Element | null = x.nextElementSibling; tail.appendChild(x); x = nx; }
      list.after(tail);
      if (list.tagName === 'OL') {
        const start = (+(list.getAttribute('start') ?? 1) || 1) + list.children.length;
        tail.setAttribute('start', String(start));
      }
      anchor = tail;
    } else anchor = list;
  }
  anchor.parentNode!.insertBefore(t, anchor);
  const lists = new Set<HTMLElement>();
  for (const b of blocks) {
    const p = b.parentElement;
    b.remove();
    if (p && /^(UL|OL)$/.test(p.tagName)) lists.add(p);
  }
  lists.forEach((l) => { if (!l.querySelector('li')) l.remove(); });
  // Word luôn có một đoạn sau bảng
  if (!t.nextElementSibling) t.after(Object.assign(document.createElement('p'), { innerHTML: '<br>' }));
  return t;
}

/** Nội dung một ô thành các dòng (mỗi đoạn trong ô một dòng) */
function cellLines(c: HTMLTableCellElement): DocumentFragment[] {
  const blocks = Array.from(c.children).filter((x) => /^(P|H[1-6]|LI|DIV|BLOCKQUOTE)$/.test(x.tagName));
  const whole = () => { const r = document.createRange(); r.selectNodeContents(c); return r.cloneContents(); };
  if (!blocks.length) return [whole()];
  return blocks.map((b) => { const r = document.createRange(); r.selectNodeContents(b); return r.cloneContents(); });
}

const tabSpan = () => {
  const s = document.createElement('span');
  s.className = 'tabst none'; s.contentEditable = 'false'; s.style.width = '36px'; s.innerHTML = '&nbsp;';
  return s;
};

/** Chuyển bảng thành văn bản: Dấu đoạn (mỗi ô một đoạn), Tab, Dấu phẩy, Khác (mỗi hàng một đoạn).
 *  Bảng lồng: convertNested = true thì cũng chuyển thành chữ, không thì giữ nguyên bảng lồng trong đoạn. */
export function tableToText(t: HTMLTableElement, s: Sep, convertNested = true): HTMLElement[] {
  const out: HTMLElement[] = [];
  const newP = () => { const p = document.createElement('p'); out.push(p); return p; };
  const put = (p: HTMLElement, f: DocumentFragment) => {
    if (convertNested) f.querySelectorAll('table').forEach((n) => {
      const ps = tableToText(n as HTMLTableElement, { kind: 'tab' }, true);
      const frag = document.createDocumentFragment(); ps.forEach((x, i) => { if (i) frag.appendChild(document.createElement('br')); while (x.firstChild) frag.appendChild(x.firstChild); });
      n.replaceWith(frag);
    });
    p.appendChild(f);
  };
  for (const tr of rowsOf(t)) {
    const cells = Array.from(tr.cells);
    if (s.kind === 'para') {
      for (const c of cells) for (const ln of cellLines(c)) put(newP(), ln);
      continue;
    }
    let p = newP();
    cells.forEach((c, ci) => {
      if (ci) {
        if (s.kind === 'tab') p.appendChild(tabSpan());
        else p.appendChild(document.createTextNode(sepChar(s)));
      }
      cellLines(c).forEach((ln, li) => { if (li) p = newP(); put(p, ln); });
    });
  }
  out.forEach((p) => {
    p.querySelectorAll('br').forEach((b) => { if (!b.nextSibling && b.parentElement === p && p.childNodes.length > 1) b.remove(); });
    if (!(p.textContent ?? '').length && !p.querySelector('img,svg,br,.tabst')) p.innerHTML = '<br>';
  });
  return out;
}
