/* =====================================================================
   Bố cục trang của Writer: khổ giấy, lề, phân trang theo khối,
   ngắt trang/section, số trang, số dòng, đổi kiểu chữ
   ===================================================================== */

export const MM = 96 / 25.4; // px trên 1 mm
export const GAP = 22; // khoảng cách giữa các trang (px)

export const PAPERS: Record<string, [number, number]> = {
  A4: [210, 297], A3: [297, 420], A5: [148, 210], B5: [176, 250], Letter: [215.9, 279.4], Legal: [215.9, 355.6],
};

export type Margins = { t: number; b: number; l: number; r: number; gutter: number }; // mm
export const MARGIN_PRESETS: { name: string; desc: string; m: Margins }[] = [
  { name: 'Văn bản hành chính', desc: 'Trên 2 · Dưới 2 · Trái 3 · Phải 1,5 cm', m: { t: 20, b: 20, l: 30, r: 15, gutter: 0 } },
  { name: 'Thông thường', desc: 'Trên 2,54 · Dưới 2,54 · Trái 2,54 · Phải 2,54 cm', m: { t: 25.4, b: 25.4, l: 25.4, r: 25.4, gutter: 0 } },
  { name: 'Hẹp', desc: 'Trên 1,27 · Dưới 1,27 · Trái 1,27 · Phải 1,27 cm', m: { t: 12.7, b: 12.7, l: 12.7, r: 12.7, gutter: 0 } },
  { name: 'Vừa', desc: 'Trên 2,54 · Dưới 2,54 · Trái 1,91 · Phải 1,91 cm', m: { t: 25.4, b: 25.4, l: 19.1, r: 19.1, gutter: 0 } },
  { name: 'Rộng', desc: 'Trên 2,54 · Dưới 2,54 · Trái 5,08 · Phải 5,08 cm', m: { t: 25.4, b: 25.4, l: 50.8, r: 50.8, gutter: 0 } },
  { name: 'Đóng gáy', desc: 'Như thông thường + lề gáy 1,27 cm', m: { t: 25.4, b: 25.4, l: 25.4, r: 25.4, gutter: 12.7 } },
];

export interface PageSetup {
  paper: string; // tên khổ hoặc 'Tùy chỉnh'
  custom: [number, number];
  landscape: boolean;
  m: Margins;
  hdrDist: number; // mm từ mép trên
  ftrDist: number; // mm từ mép dưới
  diffFirst: boolean;
  diffOddEven: boolean;
  coverVAlign: 'top' | 'center' | 'justify' | 'bottom';
  start: number; // số trang bắt đầu của section nội dung
  numFmt: '1' | 'i' | 'I' | 'a' | 'A';
  lineNums: 'none' | 'continuous' | 'page' | 'section';
  hyphen: boolean;
  multi?: 'normal' | 'mirror' | 'two' | 'book'; // nhiều trang: bình thường, lề đối xứng, 2 trang/tờ, gấp sách
  gutterPos?: 'left' | 'top';
  vAlignBody?: 'top' | 'center' | 'justify' | 'bottom';
}

export const pageSize = (s: PageSetup): [number, number] => {
  const [w, h] = s.paper === 'Tùy chỉnh' ? s.custom : PAPERS[s.paper] ?? PAPERS.A4;
  return s.landscape ? [h, w] : [w, h];
};

/* ---------- định dạng số trang ---------- */
const roman = (n: number) => {
  const t: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let s = '';
  for (const [v, r] of t) while (n >= v) { s += r; n -= v; }
  return s;
};
const letters = (n: number) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
export function fmtNum(n: number, f: PageSetup['numFmt']) {
  if (f === 'i') return roman(n);
  if (f === 'I') return roman(n).toUpperCase();
  if (f === 'a') return letters(n);
  if (f === 'A') return letters(n).toUpperCase();
  return String(n);
}

/* ---------- phân trang theo khối ----------
   Mỗi khối cấp cao (đoạn, tiêu đề, bảng, danh sách) không bị cắt ngang:
   nếu tràn qua lề dưới thì đẩy sang đầu trang sau. Tiêu đề luôn đi cùng
   đoạn sau (Giữ với đoạn sau). Dấu ngắt trang/section đẩy phần sau sang trang mới. */
export interface PaginateOpts {
  pageH: number; // px
  top: number; // lề trên px
  bottom: number; // lề dưới px
  startNum: number;
}
export function clearPagination(ed: HTMLElement) {
  ed.querySelectorAll<HTMLElement>('[data-push]').forEach((b) => {
    b.style.marginTop = b.dataset.omt ?? '';
    delete b.dataset.push;
    delete b.dataset.omt;
  });
  ed.querySelectorAll<HTMLElement>(':scope > .brk').forEach((b) => (b.style.height = ''));
}

export function paginate(flow: HTMLElement, ed: HTMLElement, o: PaginateOpts): number {
  clearPagination(ed);
  const P = o.pageH + GAP;
  const usable = o.pageH - o.top - o.bottom;
  const fr = flow.getBoundingClientRect();
  const z = fr.height / (flow.offsetHeight || 1) || 1;
  const Y = (el: Element) => (el.getBoundingClientRect().top - fr.top) / z;
  const Hh = (el: HTMLElement) => el.getBoundingClientRect().height / z;
  const blocks = (Array.from(ed.children) as HTMLElement[]).filter((b) => getComputedStyle(b).position !== 'absolute');
  const pushTo = (el: HTMLElement, target: number) => {
    if (!el.dataset.push) {
      el.dataset.omt = el.style.marginTop;
      el.dataset.push = '1';
    }
    const cur = parseFloat(getComputedStyle(el).marginTop) || 0;
    el.style.marginTop = cur + (target - Y(el)) + 'px';
    const d = target - Y(el);
    if (Math.abs(d) > 0.5) el.style.marginTop = parseFloat(el.style.marginTop) + d + 'px';
  };
  const isHeading = (el: HTMLElement) => /^H[1-6]$/.test(el.tagName) || el.dataset.keep === '1';
  let guard = 0;
  for (let i = 0; i < blocks.length && guard++ < 5000; i++) {
    const el = blocks[i];
    const y = Y(el);
    const pg = Math.floor(y / P);
    const pageTop = pg * P;
    const limit = pageTop + o.pageH - o.bottom;
    const brk = el.dataset.brk;
    if (el.classList.contains('brk') && brk && brk !== 'sec-cont' && brk !== 'col') {
      let target = pg + 1;
      if (brk === 'sec-even' || brk === 'sec-odd') {
        const want = brk === 'sec-even' ? 0 : 1;
        while ((target + o.startNum) % 2 !== want) target++;
      }
      const next = blocks[i + 1];
      const goal = target * P + o.top;
      el.style.height = Math.max(0, goal - y - (next ? parseFloat(getComputedStyle(next).marginTop) || 0 : 0)) + 'px';
      if (next) {
        const d = goal - Y(next);
        if (Math.abs(d) > 0.5) el.style.height = parseFloat(el.style.height) + d + 'px';
      }
      continue;
    }
    const h = Hh(el);
    const atTop = y <= pageTop + o.top + 1;
    const pbb = el.dataset.pbb === '1' && !atTop;
    const overflow = y + h > limit + 0.5 && !atTop && (h <= usable || y > pageTop + o.top + usable * 0.6);
    const inGap = y > pageTop + o.pageH - o.bottom;
    if (pbb || overflow || inGap) {
      // giữ tiêu đề đi cùng đoạn sau
      const prev = blocks[i - 1];
      if (!pbb && prev && isHeading(prev) && Math.floor(Y(prev) / P) === pg && Y(prev) > pageTop + o.top + 1) {
        pushTo(prev, (pg + 1) * P + o.top);
        continue;
      }
      pushTo(el, (pg + 1) * P + o.top);
    }
  }
  const last = blocks[blocks.length - 1];
  const end = last ? Y(last) + Hh(last) : 0;
  return Math.max(1, Math.floor(Math.max(0, end - 1) / P) + 1);
}

/** Tọa độ các dòng chữ để đánh số dòng */
export function lineTops(flow: HTMLElement, ed: HTMLElement): number[] {
  const fr = flow.getBoundingClientRect();
  const z = fr.height / (flow.offsetHeight || 1) || 1;
  const out: number[] = [];
  const blocks = ed.querySelectorAll(':scope > p, :scope > h1, :scope > h2, :scope > h3, :scope > ul > li, :scope > ol > li, :scope > .cols > p');
  blocks.forEach((b) => {
    const r = document.createRange();
    r.selectNodeContents(b);
    const rects = Array.from(r.getClientRects()).filter((rc) => rc.height >= 2).sort((a, c) => a.top - c.top);
    let top = -1e9, bottom = -1e9;
    rects.forEach((rc) => {
      if (rc.top < bottom - 3) { bottom = Math.max(bottom, rc.bottom); return; }
      if (bottom > -1e9) out.push((bottom - fr.top) / z);
      top = rc.top; bottom = rc.bottom;
    });
    if (bottom > -1e9) out.push((bottom - fr.top) / z);
    void top;
  });
  return out.sort((a, b) => a - b);
}

/* ---------- chèn ngắt ---------- */
export const BREAK_LABEL: Record<string, string> = {
  page: 'Ngắt trang',
  col: 'Ngắt cột',
  'sec-next': 'Ngắt section (Trang kế tiếp)',
  'sec-cont': 'Ngắt section (Liên tục)',
  'sec-even': 'Ngắt section (Trang chẵn)',
  'sec-odd': 'Ngắt section (Trang lẻ)',
};
/** Tách khối chứa con trỏ và chèn dấu ngắt vào giữa, luôn ở cấp cao nhất */
export function insertBreak(ed: HTMLElement, kind: string): boolean {
  const s = window.getSelection();
  if (!s || !s.rangeCount) return false;
  let node: Node | null = s.getRangeAt(0).startContainer;
  if (!ed.contains(node)) return false;
  const brk = document.createElement('div');
  brk.className = 'brk';
  brk.dataset.brk = kind;
  brk.contentEditable = 'false';
  brk.innerHTML = `<span>${BREAK_LABEL[kind] ?? 'Ngắt'}</span>`;
  // ngắt cột nằm trong vùng nhiều cột, các ngắt khác ở cấp tài liệu
  const el = (node.nodeType === 1 ? node : node.parentElement) as HTMLElement;
  const container = (kind === 'col' ? el.closest('.cols') : null) ?? ed;
  let block: Node | null = node;
  while (block && block.parentNode !== container) block = block.parentNode;
  if (!block) return false;
  const r = s.getRangeAt(0).cloneRange();
  r.collapse(true);
  if (block.nodeType === 1 && ((block as HTMLElement).tagName === 'TABLE' || (block as HTMLElement).classList.contains('brk'))) {
    container.insertBefore(brk, block.nextSibling);
    const p = document.createElement('p');
    p.innerHTML = '<br>';
    container.insertBefore(p, brk.nextSibling);
    placeCaret(p);
    return true;
  }
  // phần sau con trỏ
  r.setEndAfter(block);
  const rest = r.extractContents();
  container.insertBefore(brk, block.nextSibling);
  let after = rest.firstChild as HTMLElement | null;
  if (!after || !(after.textContent ?? '').trim()) {
    after = document.createElement('p');
    after.innerHTML = '<br>';
    container.insertBefore(after, brk.nextSibling);
  } else {
    container.insertBefore(rest, brk.nextSibling);
    after = brk.nextSibling as HTMLElement;
  }
  if (block.nodeType === 1 && !(block.textContent ?? '').trim() && !(block as HTMLElement).querySelector('img,table')) (block as HTMLElement).innerHTML = '<br>';
  placeCaret(after);
  return true;
}
export function placeCaret(el: Node, atEnd = false) {
  const s = window.getSelection()!;
  const r = document.createRange();
  r.selectNodeContents(el);
  r.collapse(!atEnd);
  s.removeAllRanges();
  s.addRange(r);
}

/* ---------- đổi kiểu chữ: giữ định dạng và vùng chọn ---------- */
export type CaseMode = 'sentence' | 'lower' | 'upper' | 'title' | 'toggle';
export function transformCase(t: string, mode: CaseMode): string {
  const lower = t.toLocaleLowerCase('vi');
  if (mode === 'upper') return t.toLocaleUpperCase('vi');
  if (mode === 'lower') return lower;
  if (mode === 'title') return lower.replace(/(^|[\s(“"'‘\-–/])(\p{L})/gu, (_, a: string, b: string) => a + b.toLocaleUpperCase('vi'));
  if (mode === 'sentence') return lower.replace(/(^\s*|[.!?…]\s+|\n\s*)(\p{L})/gu, (_, a: string, b: string) => a + b.toLocaleUpperCase('vi'));
  return Array.from(t).map((ch) => (ch === ch.toLocaleUpperCase('vi') ? ch.toLocaleLowerCase('vi') : ch.toLocaleUpperCase('vi'))).join('');
}
export function changeCaseInSelection(mode: CaseMode | 'cycle'): CaseMode | null {
  const s = window.getSelection();
  if (!s || !s.rangeCount || s.isCollapsed) return null;
  const range = s.getRangeAt(0);
  const root = range.commonAncestorContainer;
  const nodes: { n: Text; a: number; b: number }[] = [];
  const walker = document.createTreeWalker(root.nodeType === 3 ? root.parentNode! : root, NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    const n = walker.currentNode as Text;
    if (!range.intersectsNode(n)) continue;
    const a = n === range.startContainer ? range.startOffset : 0;
    const b = n === range.endContainer ? range.endOffset : n.data.length;
    if (b > a) nodes.push({ n, a, b });
  }
  const full = nodes.map((x) => x.n.data.slice(x.a, x.b)).join('');
  let m: CaseMode;
  if (mode === 'cycle') {
    // Shift+F3: thường → HOA → Hoa Mỗi Từ → thường
    m = full === full.toLocaleLowerCase('vi') ? 'upper' : full === full.toLocaleUpperCase('vi') ? 'title' : 'lower';
  } else m = mode;
  const out = transformCase(full, m);
  if (out.length !== full.length) return m;
  let k = 0;
  const sc = range.startContainer, so = range.startOffset, ec = range.endContainer, eo = range.endOffset;
  nodes.forEach((x) => {
    const len = x.b - x.a;
    x.n.data = x.n.data.slice(0, x.a) + out.slice(k, k + len) + x.n.data.slice(x.b);
    k += len;
  });
  const r = document.createRange();
  r.setStart(sc, so);
  r.setEnd(ec, eo);
  s.removeAllRanges();
  s.addRange(r);
  return m;
}
