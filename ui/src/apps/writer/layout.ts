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
  /** Section cuối (khi tài liệu có nhiều section): ô nào "Liên kết với trước", đánh số trang riêng */
  hfLink?: { hdr: [boolean, boolean, boolean]; ftr: [boolean, boolean, boolean] };
  pnLast?: { restart: boolean; start: number; fmt: '1' | 'i' | 'I' | 'a' | 'A' };
  /** Số trang đặt ở vị trí tùy chỉnh (cách mép giấy theo mm, trong/ngoài theo trang chẵn lẻ, cạnh bên xoay chữ) – cả tài liệu */
  pnPos?: PnPos | null;
}
/** Vị trí số trang tùy chỉnh (phục vụ in hai mặt, đóng quyển, trang ngang) */
export interface PnPos {
  zone: 'hdr' | 'ftr' | 'side'; // đầu trang, chân trang, cạnh bên (chữ xoay 90° – trang ngang đóng quyển)
  align: 'left' | 'center' | 'right' | 'inside' | 'outside'; // trong/ngoài: đổi bên theo trang lẻ/chẵn (gáy sách)
  side: number; // mm từ mép giấy trái/phải (căn trái/phải/trong/ngoài; cạnh bên: từ mép bên)
  edge: number; // mm từ mép giấy trên (đầu trang) hoặc dưới (chân trang)
  tpl: string; // '{PAGE}', 'Trang {PAGE}', '– {PAGE} –', '{PAGE}/{PAGES}'
  size?: number; // cỡ chữ pt
}
/** Số trang tùy chỉnh nằm bên trái hay phải của trang có số n (trang lẻ = mặt trước: gáy bên trái) */
export function pnPosSide(p: PnPos, n: number): 'left' | 'center' | 'right' {
  const odd = Math.abs(n) % 2 === 1;
  if (p.align === 'inside') return odd ? 'left' : 'right';
  if (p.align === 'outside') return odd ? 'right' : 'left';
  if (p.zone === 'side' && p.align === 'center') return odd ? 'right' : 'left';
  return p.align;
}

/** Khổ giấy, hướng, lề của một section (W29: trang ngang xen trang dọc) – mỗi dấu ngắt section giữ của section kết thúc tại đó
    (data-pg); section cuối dùng thiết lập trang chung */
export type SecGeo = Pick<PageSetup, 'paper' | 'custom' | 'landscape' | 'm' | 'hdrDist' | 'ftrDist'>;
export const geoOf = (s: SecGeo): SecGeo => ({ paper: s.paper, custom: [s.custom[0], s.custom[1]], landscape: s.landscape, m: { ...s.m }, hdrDist: s.hdrDist, ftrDist: s.ftrDist });
export const geoKeyOf = (s: SecGeo) => { const [w, h] = pageSize(s as PageSetup); return [w, h, s.m.t, s.m.b, s.m.l, s.m.r, s.m.gutter, s.hdrDist, s.ftrDist].map((x) => Math.round(x * 10) / 10).join(','); };
export const readSecGeo = (el: Element | null | undefined): SecGeo | null => { const v = el?.getAttribute('data-pg'); if (!v) return null; try { return JSON.parse(v) as SecGeo; } catch { return null; } };

export const DEFAULT_SETUP_BASE: PageSetup = {
  paper: 'A4', custom: [210, 297], landscape: false, m: { ...MARGIN_PRESETS[0].m }, hdrDist: 10, ftrDist: 10,
  diffFirst: false, diffOddEven: false, coverVAlign: 'center', start: 1, numFmt: '1', lineNums: 'none', hyphen: false,
};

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
  /** tệp Word 2013+ (compatibilityMode ≥ 15): hàng đầu "không cho ngắt" không vừa thì hàng tiêu đề bảng sang trang cùng */
  compat15?: boolean;
  pageH: number; // px
  top: number; // lề trên px
  bottom: number; // lề dưới px
  startNum: number;
  /** lề trên/dưới thật của trang pg (px) thuộc section sec, khi đầu/chân trang cao hơn lề – chữ bị đẩy vào như Word;
   *  bỏ trống = lề của section (secs) hoặc top/bottom */
  topAt?: (pg: number, sec: number) => number;
  bottomAt?: (pg: number, sec: number) => number;
  /** Khổ trang theo section (W29 – trang ngang xen trang dọc như Word): chiều cao trang h, lề trên t, lề dưới b (px) của
   *  section thứ s theo thứ tự dấu ngắt section trong tài liệu (section cuối = thiết lập trang chung); thiếu = pageH/top/bottom */
  secs?: { h: number; t: number; b: number }[];
  /** xem nhiều trang: mỗi trang chiếm một ô cao bằng nhau (trang thấp hơn để trống phần dưới) – lưới cột CSS chia đúng trang */
  slot?: number;
  /** Chia trang lại từng phần (tài liệu dài): khối cấp cao đầu tiên bị sửa từ lần chia trang trước (lề, khổ giấy, đầu/chân trang
   *  không đổi). Chỉ chia lại từ trang trước trang có khối đó, tới khối đầu tiên vẫn bắt đầu một trang như cũ (sau dấu ngắt
   *  trang, đề mục sang trang mới, khối bị đẩy sang trang) – phần sau giữ nguyên, chỉ dời đúng số trang chênh lệch. */
  from?: HTMLElement | null;
  /** khối cuối cùng bị sửa (chỉ hội tụ – giữ bố cục cũ – ở phía sau khối này) */
  to?: HTMLElement | null;
  /** lề đối xứng (trang trái/phải): section đánh số lại từ N phải bắt đầu ở trang cùng phía với số N – Word chèn trang trắng khi in/xuất PDF */
  mirror?: boolean;
  /** số trang bắt đầu lại của section thứ k (null = đánh số tiếp) */
  secRestart?: (k: number) => number | null;
}
let composing = false;
/** Đang gõ bộ gõ (IME): không chèn/xóa nút trong đoạn để không làm hỏng ký tự đang ghép */
export const setComposing = (v: boolean) => { composing = v; };

/** trả lại vị trí/lề dưới của ảnh "Trên và dưới" đã kéo lên khi chia trang (op tbq) */
function untbq(b: HTMLElement) {
  const o = (b.dataset.otb ?? '||').split('|');
  b.style.position = o[0]; b.style.top = o[1]; b.style.marginBottom = o[2];
  delete b.dataset.tbq; delete b.dataset.otb;
}
export function clearPagination(ed: HTMLElement) {
  ed.parentElement?.querySelectorAll(':scope > .pg-ovl').forEach((x) => x.remove()); // lớp phủ bảng chạy qua trang
  ed.querySelectorAll<HTMLElement>('[data-tbq]').forEach((b) => { untbq(b); });
  ed.querySelectorAll<HTMLElement>('[data-push]').forEach((b) => {
    b.style.marginTop = b.dataset.omt ?? '';
    delete b.dataset.push;
    delete b.dataset.omt;
  });
  ed.querySelectorAll<HTMLElement>(':scope > .brk').forEach((b) => (b.style.height = ''));
  ed.querySelectorAll<HTMLElement>('[data-pgva]').forEach((c) => delete c.dataset.pgva);
  const gaps = ed.querySelectorAll<HTMLElement>('.pg-gap');
  if (gaps.length) {
    const parents = new Set<Node>();
    gaps.forEach((g) => { if (g.parentNode) parents.add(g.parentNode); g.remove(); });
    parents.forEach((p) => p.normalize());
  }
}

/** Section khác bề rộng (trang ngang xen trang dọc – W29): các khối cấp cao của section s dời ngang sx và giãn thêm sw (px) để
 *  dàn theo vùng chữ của trang mình (tw = bề rộng vùng chữ section đó). Dùng lề !important qua biến CSS (.ed > [data-sx]) –
 *  lề thụt của đoạn (style margin-left/right) giữ nguyên trong thuộc tính style: lưu, hộp Đoạn văn, thước đọc đúng.
 *  cols = null: tài liệu một khổ → gỡ hết. Trả về true khi có thay đổi DOM. */
export type SecCol = { sx: number; sw: number; tw: number };
export function applySecCols(ed: HTMLElement, cols: SecCol[] | null): boolean {
  let changed = false;
  const kids = Array.from(ed.children) as HTMLElement[];
  // bảng căn giữa rộng hơn vùng chữ: Word căn giữa theo lề – thò ra đều hai bên (lề auto của CSS chỉ cho tràn sang phải)
  const wide = (b: HTMLElement, tw: number) => b.tagName === 'TABLE' && b.style.marginLeft === 'auto' && b.style.marginRight === 'auto' && b.offsetWidth > tw + 0.5;
  const autoTables: { b: HTMLElement; c: SecCol }[] = [];
  if (!cols) {
    const tw = ed.clientWidth;
    for (const b of kids) {
      if (wide(b, tw)) autoTables.push({ b, c: { sx: 0, sw: 0, tw } });
      else if (b.dataset.sx !== undefined) { unSx(b); changed = true; }
    }
  }
  let s = 0;
  if (cols) for (const b of kids) {
    if (b.classList.contains('pg-gap')) continue;
    const c = cols[Math.min(s, cols.length - 1)];
    if (b.classList.contains('brk') && (b.dataset.brk ?? '').startsWith('sec')) s++; // dấu ngắt thuộc section nó kết thúc
    if (!c || (Math.abs(c.sx) < 0.5 && Math.abs(c.sw) < 0.5)) { if (c && wide(b, c.tw)) autoTables.push({ b, c }); else if (b.dataset.sx !== undefined) { unSx(b); changed = true; } continue; }
    const ml = b.style.marginLeft, mr = b.style.marginRight;
    if (ml === 'auto') { autoTables.push({ b, c }); continue; }
    // bảng bề rộng % (tblW pct): % của vùng chữ section mình, không phải của khung soạn thảo (rộng theo trang ngang)
    const pw = b.tagName === 'TABLE' && /%$/.test(b.style.width) ? parseFloat(b.style.width) : NaN;
    const key = `${c.sx.toFixed(1)},${c.sw.toFixed(1)},${ml},${mr},${pw}`;
    if (b.dataset.sx === key) continue;
    if (pw >= 0) b.style.setProperty('--spw', (c.tw * pw) / 100 + 'px'); else b.style.removeProperty('--spw');
    // lề của lớp kiểu (danh sách, trích dẫn…) khi đoạn không ghi lề riêng: đo một lần lúc chưa dời
    if (b.dataset.sx === undefined) { const cs = getComputedStyle(b); b.dataset.cml = ml ? '' : cs.marginLeft; b.dataset.cmr = mr ? '' : cs.marginRight; }
    b.style.setProperty('--oml', ml || b.dataset.cml || '0px');
    b.style.setProperty('--omr', mr || b.dataset.cmr || '0px');
    b.style.setProperty('--sx', c.sx + 'px'); b.style.setProperty('--sw', c.sw + 'px');
    b.dataset.sx = key; changed = true;
  }
  // bảng căn giữa/căn phải (lề auto): căn lại trong vùng chữ của section
  for (const { b, c } of autoTables) {
    const w = b.offsetWidth, right = b.style.marginRight !== 'auto';
    const off = right ? c.tw - w - (parseFloat(b.style.marginRight) || 0) : (c.tw - w) / 2;
    const key = `a${c.sx.toFixed(1)},${c.sw.toFixed(1)},${c.tw.toFixed(1)},${Math.round(w)}`;
    if (b.dataset.sx === key) continue;
    b.style.setProperty('--oml', off + 'px'); b.style.setProperty('--omr', '0px');
    b.style.setProperty('--sx', c.sx + 'px'); b.style.setProperty('--sw', c.sw + 'px');
    b.dataset.sx = key; changed = true;
  }
  return changed;
}
/** lề trái/phải của chính khối (px), không tính phần dời theo trang ngang (data-sx) */
export function ownMargins(b: HTMLElement): { l: number; r: number } {
  const cs = getComputedStyle(b);
  const l = parseFloat(cs.marginLeft) || 0, r = parseFloat(cs.marginRight) || 0;
  if (b.dataset.sx === undefined) return { l, r };
  const sx = parseFloat(b.style.getPropertyValue('--sx')) || 0, sw = parseFloat(b.style.getPropertyValue('--sw')) || 0;
  return { l: l - sx, r: r + sx + sw };
}
function unSx(b: HTMLElement) {
  for (const k of ['--oml', '--omr', '--sx', '--sw', '--spw']) b.style.removeProperty(k);
  delete b.dataset.sx; delete b.dataset.cml; delete b.dataset.cmr;
  if (!b.getAttribute('style')) b.removeAttribute('style');
}
/** HTML lưu/sao chép: bỏ phần dời theo section (biến CSS, data-sx) – chỉ là bố cục hiển thị */
export const stripSecCols = (html: string) => html.replace(/ data-(?:sx|cml|cmr)="[^"]*"/g, '').replace(/--(?:oml|omr|sx|sw|spw):\s*[^;"]*;?\s*/g, '').replace(/ style="\s*"/g, '');

/** Backspace/Delete khi con trỏ đứng sát khoảng trống chia trang (.pg-gap: khoảng trong đoạn, khối đệm trước đoạn): gỡ các
    khoảng trống đó trước khi trình duyệt xử lý phím – không thì trình duyệt xóa khoảng trống (phần tử không sửa được) thay vì
    ký tự cuối dòng trên / gộp với đoạn trước như Word. Chia trang chạy lại sau khi gõ sẽ dựng lại khoảng trống. */
export function dropGapsAtCaret(root: HTMLElement, back: boolean) {
  const s = window.getSelection();
  if (!s?.rangeCount || !s.isCollapsed) return;
  const caret = s.getRangeAt(0);
  if (!root.contains(caret.startContainer)) return;
  const sc = caret.startContainer;
  const b = (sc.nodeType === 1 ? (sc as Element) : sc.parentElement)?.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, table');
  if (!b || !root.contains(b)) return;
  const cand: HTMLElement[] = Array.from(b.querySelectorAll<HTMLElement>('.pg-gap'));
  for (let n = back ? b.previousElementSibling : b.nextElementSibling; n && n.classList.contains('pg-gap'); n = back ? n.previousElementSibling : n.nextElementSibling) cand.push(n as HTMLElement);
  const drop = cand.filter((g) => {
    const r = document.createRange();
    try {
      if (back) { if (caret.comparePoint(g, 0) >= 0) return false; r.setStartAfter(g); r.setEnd(caret.startContainer, caret.startOffset); }
      else { if (caret.comparePoint(g, 0) < 0) return false; r.setStart(caret.startContainer, caret.startOffset); r.setEndBefore(g); }
    } catch { return false; }
    const f = r.cloneContents();
    f.querySelectorAll('.pg-gap').forEach((x) => x.remove());
    return !(f.textContent ?? '').replace(/\u200B/g, '') && !f.querySelector('img, br, table, hr, .kobj, .eq, .tabst, .wsh, .chart');
  });
  if (!drop.length) return;
  const parents = new Set<Node>();
  drop.forEach((g) => { if (g.parentNode) parents.add(g.parentNode); g.remove(); });
  // nút chữ bị tách bởi khoảng trống: không gộp lại ở đây để con trỏ giữ nguyên chỗ (relayout gộp sau)
  void parents;
}

/** Xem nhiều trang (W18): trang xếp thành lưới bằng cột CSS (column-height = một trang + khe). Ở chỗ ngắt cột trình duyệt
    cắt bỏ lề trên (margin) của khối → khoảng "đẩy sang trang" bằng margin-top đổi thành khối đệm div.pg-gap.pg-sp đứng
    trước (khối ngay sau dấu ngắt trang: dồn lề trên vào dấu ngắt) sao cho vị trí mọi dòng y hệt bố cục một cột.
    Gọi khi đang ở bố cục một cột, ngay sau paginate; clearPagination/bản chụp lịch sử trả lại như cũ. */
export function padPushes(ed: HTMLElement) {
  const had = ed.classList.contains('lsh-off');
  ed.classList.add('lsh-off'); // đo vị trí hộp tự nhiên như lúc chia trang
  try { padPushesIn(ed); } finally { if (!had) ed.classList.remove('lsh-off'); }
}
function padPushesIn(ed: HTMLElement) {
  const fr = ed.getBoundingClientRect();
  const z = fr.height / (ed.offsetHeight || 1) || 1;
  const num = (v: string) => parseFloat(v) || 0;
  const inFlow = (e: Element) => { if ((e as HTMLElement).classList.contains('pg-gap')) return false; const cs = getComputedStyle(e); return cs.display !== 'none' && cs.float === 'none' && cs.position !== 'absolute' && cs.position !== 'fixed'; };
  const prevOf = (b: Element) => { let p = b.previousElementSibling; while (p && !inFlow(p)) p = p.previousElementSibling; return p as HTMLElement | null; };
  // khối ngay sau dấu ngắt trang/section: lề trên bị cắt ở đầu cột → dồn vào chiều cao dấu ngắt
  const brkNext = Array.from(ed.querySelectorAll<HTMLElement>(':scope > .brk')).filter((b) => b.style.height).map((b) => ({ b, n: b.nextElementSibling as HTMLElement | null })).filter((x) => x.n && x.n.dataset.push === undefined && num(getComputedStyle(x.n).marginTop) > 0.5);
  const els = Array.from(ed.querySelectorAll<HTMLElement>('[data-push]'));
  // pha đọc
  const info = els.map((b) => {
    const p = prevOf(b), par = b.parentElement!;
    const pcs = getComputedStyle(par);
    const top0 = p ? p.getBoundingClientRect().bottom : par.getBoundingClientRect().top + (num(pcs.borderTopWidth) + num(pcs.paddingTop)) * z;
    return { b, gap: (b.getBoundingClientRect().top - top0) / z, mbPrev: p ? num(getComputedStyle(p).marginBottom) : 0, hasPrev: !!p, mt0: b.style.marginTop };
  });
  const bm = brkNext.map((x) => num(getComputedStyle(x.n!).marginTop));
  // pha ghi: trả lề gốc rồi đọc lề gốc (chỉ tính lại kiểu, không dựng lại bố cục giữa chừng)
  for (const x of info) x.b.style.marginTop = x.b.dataset.omt ?? '';
  const omt = info.map((x) => num(getComputedStyle(x.b).marginTop));
  info.forEach((x, i) => {
    // khối đệm đứng trước (khối rỗng có chiều cao được trình duyệt chia qua chỗ ngắt cột; padding thì không – cả khối bị đẩy sang)
    const h = x.gap - (x.hasPrev ? x.mbPrev : 0) - omt[i];
    if (h <= 0.5) { x.b.style.marginTop = x.mt0; return; }
    const sp = document.createElement('div');
    sp.className = 'pg-gap pg-sp';
    sp.contentEditable = 'false';
    sp.setAttribute('aria-hidden', 'true');
    sp.style.cssText = `height:${h.toFixed(2)}px;margin:0;padding:0;border:0`;
    x.b.before(sp);
  });
  brkNext.forEach((x, i) => {
    const n = x.n!;
    x.b.style.height = num(x.b.style.height) + bm[i] + 'px';
    n.dataset.omt = n.style.marginTop; n.dataset.push = '1';
    n.style.marginTop = '0px';
  });
}

/* ---------- vùng chọn: lưu/khôi phục theo vị trí ký tự để tách/gộp nút chữ không làm mất con trỏ ---------- */
const textOffset = (ed: HTMLElement, node: Node, off: number): number => { const r = rng(4); r.setStart(ed, 0); try { r.setEnd(node, off); } catch { return -1; } return r.toString().length; };
/** nút chữ + vị trí ứng với vị trí ký tự off. fwd: ở ranh giới hai nút chữ thì lấy đầu nút sau (con trỏ vốn ở đầu đoạn/đầu nút),
    không thì cuối nút trước. Bỏ qua chữ trong phần không sửa được (nhãn dấu ngắt trang…) để con trỏ không rơi vào đó. */
const posAt = (ed: HTMLElement, off: number, fwd = false): [Node, number] | null => {
  const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
  let acc = 0, last: Text | null = null;
  for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) {
    const l = t.data.length;
    if (t.parentElement?.closest('[contenteditable]')?.getAttribute('contenteditable') === 'false' || /^(TABLE|TBODY|THEAD|TFOOT|TR|UL|OL|COLGROUP)$/.test(t.parentElement?.tagName ?? '')) { acc += l; continue; }
    if (fwd ? acc + l > off || (acc + l === off && l === 0) : acc + l >= off) return [t, Math.max(0, off - acc)];
    acc += l; last = t;
  }
  return last ? [last, last.data.length] : null;
};
const atStart = (n: Node | null, o: number) => !!n && (n.nodeType === 1 ? o < n.childNodes.length : o === 0);
function saveSel(ed: HTMLElement): { a: number; f: number; fa: boolean; ff: boolean } | null {
  const s = window.getSelection();
  if (!s || !s.rangeCount || !s.anchorNode || !ed.contains(s.anchorNode) || !s.focusNode || !ed.contains(s.focusNode)) return null;
  return { a: textOffset(ed, s.anchorNode, s.anchorOffset), f: textOffset(ed, s.focusNode, s.focusOffset), fa: atStart(s.anchorNode, s.anchorOffset), ff: atStart(s.focusNode, s.focusOffset) };
}
function restoreSel(ed: HTMLElement, sv: { a: number; f: number; fa: boolean; ff: boolean } | null) {
  if (!sv || sv.a < 0 || sv.f < 0) return;
  const s = window.getSelection(); if (!s) return;
  // chỉ khôi phục khi vùng chọn đã bị đẩy ra khỏi nút chữ (nút bị tách/gộp) hoặc vị trí ký tự lệch
  const cur = s.anchorNode && ed.contains(s.anchorNode) ? textOffset(ed, s.anchorNode, s.anchorOffset) : -1;
  const curF = s.focusNode && ed.contains(s.focusNode) ? textOffset(ed, s.focusNode, s.focusOffset) : -1;
  // con trỏ trong đoạn trống (sau Enter): không có nút chữ để đặt lại – giữ nguyên, nếu không sẽ nhảy về cuối đoạn trước
  const inEmpty = s.isCollapsed && s.anchorNode?.nodeType === 1 && !(s.anchorNode.textContent ?? '').length;
  // vùng chọn vẫn ở đúng vị trí ký tự trên các nút còn trong tài liệu (kể cả chọn cả nội dung ô bảng sau Tab) → giữ nguyên
  const alive = !!s.anchorNode?.isConnected && !!s.focusNode?.isConnected;
  if (cur === sv.a && curF === sv.f && (s.anchorNode?.nodeType === 3 || inEmpty || alive)) return;
  const a = posAt(ed, sv.a, sv.fa), f = sv.f === sv.a && sv.ff === sv.fa ? a : posAt(ed, sv.f, sv.ff);
  if (!a || !f) return;
  try { s.setBaseAndExtent(a[0], a[1], f[0], f[1]); } catch { /* bỏ qua */ }
}

/* ---------- đo dòng ---------- */
/** Range dùng chung cho các phép đo lặp lại (mỗi lần chia trang đo hàng nghìn khối): Chromium cập nhật MỌI Range còn sống
 *  (chưa bị thu gom) mỗi khi DOM đổi – tạo Range mới cho từng khối làm việc gỡ/chèn khoảng trống chia trang chậm 10–20 lần
 *  trên tài liệu vài trăm trang. Mỗi hàm một ô riêng để không giẫm lên nhau. */
const RNG: Range[] = [];
const rng = (i: number) => (RNG[i] ??= document.createRange());
type Line = { top: number; bottom: number };
const INLINE_OBJ = 'img, .kobj, .eq, .shape, .chart, .tabst';
/** đối tượng nổi sau/trước chữ (vị trí tuyệt đối theo neo) */
const FLOAT_WRAP = /^(front|behind)$/;
/** Các dòng chữ (tọa độ theo flow) của một khối, gồm cả khối con; bỏ qua ô trống */
function linesOf(el: HTMLElement, fr: DOMRect, z: number): Line[] {
  const rects: { top: number; bottom: number }[] = [];
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) => {
      if (n.nodeType === 3) return (n.textContent ?? '').trim() ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
      const e = n as HTMLElement;
      if (e.dataset.anc !== undefined && FLOAT_WRAP.test(e.dataset.wrap ?? '')) return NodeFilter.FILTER_REJECT; // hình nổi (tuyệt đối): không thuộc dòng chữ
      if (e.matches(INLINE_OBJ)) return NodeFilter.FILTER_ACCEPT;
      if (e.classList.contains('pg-gap') || e.classList.contains('obj-layer')) return NodeFilter.FILTER_REJECT;
      return NodeFilter.FILTER_SKIP;
    },
  });
  const r = rng(0);
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    let list: DOMRectList | DOMRect[];
    if (n.nodeType === 3) { r.selectNodeContents(n); list = r.getClientRects(); } else list = [(n as HTMLElement).getBoundingClientRect()];
    for (const rc of Array.from(list)) if (rc.height >= 1) rects.push({ top: (rc.top - fr.top) / z, bottom: (rc.bottom - fr.top) / z });
  }
  rects.sort((a, b) => a.top - b.top);
  const lines: Line[] = [];
  for (const rc of rects) {
    const L = lines[lines.length - 1];
    if (L && rc.top < L.bottom - 2) { L.bottom = Math.max(L.bottom, rc.bottom); L.top = Math.min(L.top, rc.top); }
    else lines.push({ top: rc.top, bottom: rc.bottom });
  }
  return lines;
}
/** Vị trí DOM bắt đầu dòng có mép trên ≈ lineTop */
function positionOfLine(el: HTMLElement, lineTop: number, fr: DOMRect, z: number): { node: Node; offset: number } | null {
  const y0 = lineTop - 0.5;
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) => {
      if (n.nodeType === 3) return (n.textContent ?? '').length ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
      const e = n as HTMLElement;
      if (e.dataset.anc !== undefined && FLOAT_WRAP.test(e.dataset.wrap ?? '')) return NodeFilter.FILTER_REJECT;
      if (e.matches(INLINE_OBJ)) return NodeFilter.FILTER_ACCEPT;
      if (e.classList.contains('pg-gap') || e.classList.contains('obj-layer') || e.getAttribute('contenteditable') === 'false') return NodeFilter.FILTER_REJECT;
      return NodeFilter.FILTER_SKIP;
    },
  });
  const r = rng(1);
  const topOf = (t: Text, o: number): number | null => { r.setStart(t, o); r.setEnd(t, Math.min(t.data.length, o + 1)); const rc = r.getClientRects()[0]; return rc && rc.height >= 1 ? (rc.top - fr.top) / z : null; };
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    if (n.nodeType === 1) {
      const rc = (n as HTMLElement).getBoundingClientRect();
      if ((rc.top - fr.top) / z >= y0 && rc.height >= 1) return { node: n, offset: -1 };
      continue;
    }
    const t = n as Text;
    r.selectNodeContents(t);
    const rcs = Array.from(r.getClientRects()).filter((x) => x.height >= 1);
    if (!rcs.length) continue;
    const last = Math.max(...rcs.map((x) => (x.bottom - fr.top) / z));
    if (last <= lineTop + 0.5) continue; // cả nút nằm trên dòng cần tìm
    const firstTop = Math.min(...rcs.map((x) => (x.top - fr.top) / z));
    if (firstTop >= y0) return { node: t, offset: 0 };
    // tìm nhị phân ký tự đầu tiên có mép trên ≥ lineTop
    let lo = 0, hi = t.data.length - 1, ans = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      let tp = topOf(t, mid);
      let k = mid;
      while (tp === null && k < hi) { k++; tp = topOf(t, k); }
      if (tp === null) { hi = mid - 1; continue; }
      if (tp >= y0) { ans = k; hi = mid - 1; } else lo = k + 1;
    }
    if (ans >= 0) return { node: t, offset: ans };
  }
  return null;
}
const BLOCK_OWNER = 'p, li, h1, h2, h3, h4, h5, h6, td, th, .toc-row, .toc-h, blockquote, pre, figure, .caption';

/* ---------- phân trang ----------
   Khối không chia được (bảng, vùng nhiều cột, biểu đồ) đẩy nguyên sang trang sau nếu vừa một trang.
   Đoạn văn, đề mục, danh sách, mục lục được chia theo dòng: chèn khoảng trống (float toàn chiều rộng)
   ngay trước dòng đầu tiên vắt qua lề dưới để phần còn lại chạy tiếp ở đầu trang sau; giữ tối thiểu
   2 dòng ở lại và 2 dòng sang trang (widow/orphan). Đề mục luôn đi cùng đoạn sau. */
/* Thuật toán ba pha để không "đo – ghi – đo" xen kẽ (mỗi lần ghi DOM rồi đo lại buộc trình duyệt bố cục lại
   toàn bộ tài liệu; với 100 trang là ~10 giây mỗi lần chia trang). Pha 1 chỉ ĐO (tọa độ tự nhiên, chưa chia trang)
   và lập kế hoạch bằng tọa độ ảo = tọa độ đo + tổng độ dời do các khoảng trống/đẩy đã lên kế hoạch ở trên;
   pha 2 GHI toàn bộ một lượt; pha 3 đo lại một lượt và hiệu chỉnh sai số dưới điểm ảnh (cộng dồn theo thứ tự). */
/** grp/cell: khoảng trống, đẩy đoạn bên trong một ô của hàng bảng bị ngắt qua trang – các ô cùng hàng dời song song
    (hiệu chỉnh ở pha 3 tính riêng từng ô, hàng cao thêm theo ô dời nhiều nhất); m0: lề trên gốc của đoạn bị đẩy */
type PlanOp =
  | { kind: 'gap'; node: Node; offset: number; height: number; target: number; gap?: HTMLElement; grp?: number; cell?: Element; pg?: number }
  | { kind: 'push'; el: HTMLElement; margin: number; target: number; grp?: number; cell?: Element; m0?: number; pg?: number }
  | { kind: 'brk'; el: HTMLElement; height: number; goal: number; next?: HTMLElement }
  | { kind: 'trgap'; row: HTMLTableRowElement; height: number; target: number; gap?: HTMLTableRowElement }
  /** phần nối sang trang của hàng bị ngắt thấp hơn chiều cao tối thiểu của hàng: khối đệm cuối ô (Word giữ chiều cao tối thiểu cho phần nối) */
  | { kind: 'rpad'; cell: HTMLElement; height: number; gap?: HTMLElement; first?: boolean }
  /** ảnh "Trên và dưới" đầu đoạn kéo lên dy px (vị trí tương đối, không chiếm chỗ trong dòng chảy: lề dưới mb âm) – xem planTopBottom */
  | { kind: 'tbq'; el: HTMLElement; dy: number; mb: number };
/** Trang bắt đầu của từng section (pg tăng dần): trang 0 thuộc section 0; dấu ngắt section thứ s đặt trang đầu của section s+1 */
export type SecStart = { pg: number; sec: number };
/** Hình học các trang theo section: vị trí mép trên trang k (tọa độ .body-flow), chiều cao, trang tại tọa độ y. Mọi trang cùng
 *  chiều cao (tài liệu một khổ giấy) thì giữ công thức k × (cao + khe) như trước. */
export type PageGeo = { sec: (k: number) => number; h: (k: number) => number; top: (k: number) => number; at: (y: number) => number; uniform: boolean };
export function pageGeo(o: Pick<PaginateOpts, 'pageH' | 'secs' | 'slot'>, starts: SecStart[]): PageGeo {
  const sec = (k: number) => { let s = 0; for (const x of starts) { if (x.pg <= k) s = x.sec; else break; } return s; };
  const h = (k: number) => o.secs?.[sec(k)]?.h ?? o.pageH;
  const hs = o.secs?.length ? o.secs.map((x) => x.h) : [o.pageH];
  const uniform = !!o.slot || hs.every((x) => Math.abs(x - hs[0]) < 0.01);
  if (uniform) {
    const P = o.slot ?? (o.secs?.length ? o.secs[0].h : o.pageH) + GAP;
    return { sec, h, top: (k) => k * P, at: (y) => Math.floor(y / P), uniform: true };
  }
  const tops = [0];
  const top = (k: number) => { while (tops.length <= k) { const j = tops.length - 1; tops.push(tops[j] + h(j) + GAP); } return tops[k]; };
  const at = (y: number) => {
    if (y < 0) return Math.floor(y / (h(0) + GAP));
    while (tops[tops.length - 1] <= y) top(tops.length);
    let lo = 0, hi = tops.length - 1;
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (tops[mid] <= y) lo = mid; else hi = mid - 1; }
    return lo;
  };
  return { sec, h, top, at, uniform: false };
}
/** kết quả lần chia trang trước của từng vùng soạn thảo: khối bắt đầu trang → số trang; số trang; trang đầu từng section */
const LAST = new WeakMap<HTMLElement, { start: Map<HTMLElement, number>; n: number; starts: SecStart[] }>();
/** trang đầu của từng section ở lần chia trang gần nhất (vẽ trang đúng khổ, đầu/chân trang theo section) */
export const lastSecStarts = (ed: HTMLElement): SecStart[] => LAST.get(ed)?.starts ?? [{ pg: 0, sec: 0 }];
/** dòng của Word cao hơn dòng của trình duyệt ~0,01 px (đo trên PDF Word): độ dồn theo px tính từ lề trên – chỉ dùng cho dòng trong ô bảng */
const W_DRIFT = 0.0006;
/** w:contextualSpacing của kiểu riêng (data-csp = tên kiểu): bỏ khoảng cách chỉ giữa hai đoạn cùng kiểu – sinh luật CSS theo các kiểu có trong tài liệu */
let cspKeys = '';
export function syncCspRules(root: ParentNode) {
  const ks = new Set<string>();
  root.querySelectorAll('[data-csp]').forEach((e) => { const v = e.getAttribute('data-csp'); if (v && v !== '1') ks.add(v); });
  for (const k of cspKeys ? cspKeys.split('\n') : []) ks.add(k); // giữ luật cũ (nhiều tài liệu mở cùng lúc)
  ks.add('1'); // data-csp="1" (kiểu Normal): luật lồng danh sách cũng sinh ở đây
  const key = [...ks].sort().join('\n');
  if (key === cspKeys) return;
  cspKeys = key;
  let st = document.getElementById('po-csp-rules');
  if (!st) { st = document.createElement('style'); st.id = 'po-csp-rules'; document.head.appendChild(st); }
  st.textContent = [...ks].map((k) => {
    const a = `[data-csp="${CSS.escape(k)}"]`, B = `:is(p,li)${a}`, L = `li${a}`, U = ':is(ul,ol)', T = '{margin-top:0!important}', M = '{margin-bottom:0!important}';
    // Word so kiểu của hai đoạn LIỀN NHAU theo thứ tự đọc: mục con đầu tiên nối ngay sau chữ của mục cha, mục con cuối nối với mục kế của cha / đoạn sau danh sách
    return `.ed ${B} + ${B}:not([data-push])${T}.ed ${B}:has(+ ${B})${M}`
      + `.ed ${L} > ${U} > ${L}:first-child:not([data-push])${T}.ed ${B} + ${U} > ${L}:first-child:not([data-push])${T}`
      + `.ed ${U}:has(> ${L}:last-child) + ${U} > ${L}:first-child:not([data-push])${T}`
      + `.ed ${L}:has(+ ${B}) ${U}:last-child > ${L}:last-child${M}.ed ${U}:has(+ ${B}) > ${L}:last-child${M}.ed ${U}:has(+ ${B}) ${U}:last-child > ${L}:last-child${M}`
      + `.ed ${U}:has(+ ${U} > ${L}:first-child) > ${L}:last-child${M}`;
  }).join('\n');
}
/** đoạn/đề mục đánh số đang rỗng: số (::before) thả nổi để con trỏ nháy SAU số như Word (WebKit đặt con trỏ trước nội dung ::before của dòng rỗng) */
export function markBlankNumbered(root: ParentNode) {
  root.querySelectorAll<HTMLElement>(':is(h1,h2,h3,h4,h5,h6,p,li)[data-sn], :is(h1,h2,h3,h4,h5,h6), [data-ps], [data-outline], li').forEach((el) => {
    const blank = !el.textContent && !el.querySelector('img,svg,table,canvas,.kobj,.eq');
    if (!blank) { if (el.hasAttribute('data-blank')) { el.style.removeProperty('--bti'); if (!el.getAttribute('style')) el.removeAttribute('style'); el.removeAttribute('data-blank'); } return; }
    // thụt treo (text-indent âm): số thả nổi lùi ra bằng đúng khoảng treo, dòng bỏ thụt → số đứng chỗ cũ, con trỏ ngay sau số.
    // Đo lại mỗi lần (không chỉ lúc dòng mới rỗng): áp kiểu/đổi cấp/Chép định dạng trên dòng rỗng xóa thuộc tính style hoặc đổi thụt treo
    el.removeAttribute('data-blank');
    const ti = parseFloat(getComputedStyle(el).textIndent) || 0;
    el.setAttribute('data-blank', '');
    const cur = el.style.getPropertyValue('--bti');
    if (ti && cur !== ti + 'px') el.style.setProperty('--bti', ti + 'px');
    else if (!ti && cur) el.style.removeProperty('--bti');
  });
}
/** Dấu tab như Word: chữ sau tab bắt đầu ở điểm dừng kế tiếp tính từ LỀ TRÁI vùng chữ (cột/ô bảng), không phải từ thụt lề đoạn.
    Thứ tự: điểm dừng riêng của đoạn (data-tabs, cm) lớn hơn vị trí hiện tại; thụt treo (text-indent âm) có điểm dừng ngầm tại thụt
    trái; hết điểm dừng riêng thì theo điểm dừng mặc định (w:defaultTabStop, biến --dtab trên .doc) – điểm dừng mặc định nằm trước
    điểm dừng riêng cuối cùng bị bỏ. Căn phải/giữa: đoạn chữ sau tab (tới tab kế hoặc hết dòng) kết thúc/căn giữa tại điểm dừng.
    Bề rộng tab phụ thuộc tab trước trong cùng đoạn → tính theo lượt: lượt r đo tab thứ r của mọi đoạn rồi ghi một lần. */
export function layoutTabs(ed: HTMLElement) {
  const all = Array.from(ed.querySelectorAll<HTMLElement>('.tabst'));
  if (!all.length) return;
  const dtab = parseFloat(getComputedStyle(ed).getPropertyValue('--dtab')) || 48;
  const z = ed.offsetWidth ? ed.getBoundingClientRect().width / ed.offsetWidth : 1;
  const CM = 96 / 2.54;
  type Stop = { pos: number; align: string; leader: string };
  type G = { blk: HTMLElement; tabs: HTMLElement[]; stops: Stop[]; ref: number; hang: number };
  const groups = new Map<HTMLElement, G>();
  for (const t of all) {
    if (t.parentElement?.closest('[contenteditable="false"], .toc-row')) continue;
    const blk = t.parentElement?.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6');
    if (!blk || !ed.contains(blk)) continue;
    let g = groups.get(blk);
    if (!g) {
      let stops: Stop[] = [];
      try { stops = (JSON.parse(blk.dataset.tabs ?? '[]') as Stop[]).map((x) => ({ ...x, pos: x.pos * CM })).sort((a, b) => a.pos - b.pos); } catch { /* không có */ }
      // gốc đo: lề trái vùng chữ – mép trong ô bảng, hoặc mép khối cấp đầu trừ thụt lề riêng của nó (giữ độ dời section --sx)
      const cell = blk.closest<HTMLElement>('td, th');
      let ref: number;
      if (cell && ed.contains(cell)) { const cs = getComputedStyle(cell); ref = cell.getBoundingClientRect().left + (parseFloat(cs.borderLeftWidth) + parseFloat(cs.paddingLeft)) * z; }
      else {
        let a: HTMLElement = blk; while (a.parentElement && a.parentElement !== ed) a = a.parentElement;
        const sx = parseFloat(a.style.getPropertyValue('--sx')) || 0;
        ref = a.getBoundingClientRect().left - (parseFloat(getComputedStyle(a).marginLeft) - sx) * z;
      }
      const bcs = getComputedStyle(blk);
      const ti = parseFloat(bcs.textIndent) || 0;
      const hang = ti < 0 ? (blk.getBoundingClientRect().left - ref) / z + parseFloat(bcs.borderLeftWidth) + parseFloat(bcs.paddingLeft) : -1;
      g = { blk, tabs: [], stops, ref, hang };
      groups.set(blk, g);
    }
    g.tabs.push(t);
  }
  if (!groups.size) return;
  for (const g of groups.values()) for (const t of g.tabs) t.style.width = '0px';
  const rg = document.createRange();
  const maxN = Math.max(...Array.from(groups.values()).map((g) => g.tabs.length));
  for (let r = 0; r < maxN; r++) {
    const w: [HTMLElement, number, string][] = [];
    for (const g of groups.values()) {
      const t = g.tabs[r]; if (!t) continue;
      const tr = t.getBoundingClientRect();
      const x = (tr.left - g.ref) / z;
      let st: Stop | undefined = g.stops.find((s) => s.pos > x + 0.5);
      if (g.hang > x + 0.5 && (!st || g.hang < st.pos)) st = { pos: g.hang, align: 'left', leader: 'none' };
      if (!st) { const last = g.stops.length ? g.stops[g.stops.length - 1].pos : 0; st = { pos: (Math.floor(Math.max(x, last) / dtab + 1e-6) + 1) * dtab, align: 'left', leader: 'none' }; }
      let width = st.pos - x;
      if (st.align !== 'left') {
        // đoạn chữ sau tab trên cùng dòng, tới tab kế
        const nx = g.tabs[r + 1];
        rg.setStartAfter(t);
        if (nx) rg.setEndBefore(nx); else rg.setEnd(g.blk, g.blk.childNodes.length);
        let right = tr.right;
        for (const q of Array.from(rg.getClientRects())) if (Math.abs(q.top - tr.top) < tr.height + 2 && q.bottom > tr.top && q.top < tr.bottom) right = Math.max(right, q.right);
        const seg = (right - tr.right) / z;
        width -= st.align === 'center' ? seg / 2 : seg;
      }
      w.push([t, Math.max(0, width), st.leader]);
    }
    for (const [t, width, leader] of w) { t.style.width = width.toFixed(2) + 'px'; const cls = 'tabst ' + (leader || 'none'); if (t.className !== cls) t.className = cls; }
  }
}
/** Word 2013+ (chế độ tương thích 15): dòng căn đều hai bên được CO khoảng trắng tới 80% để thêm chữ vào dòng (LibreOffice gọi là
    JustifyLinesWithShrinking). Trình duyệt chỉ giãn, không co → đoạn căn đều mang data-jw, CSS đặt word-spacing âm (−20% bề rộng dấu cách,
    biến --jws trên .doc) để trình duyệt ngắt dòng như Word, rồi căn đều giãn lại cho đủ dòng. Đo 8 tập hồ sơ có PDF Word: khớp xuống dòng 83% → 93%. */
export function markJustify(ed: HTMLElement) {
  const on = !!getComputedStyle(ed).getPropertyValue('--jws').trim();
  ed.querySelectorAll<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6, blockquote').forEach((el) => {
    const j = on && getComputedStyle(el).textAlign === 'justify';
    if (j !== el.hasAttribute('data-jw')) el.toggleAttribute('data-jw', j);
  });
}
/* Word 2013+ quyết định chữ cuối dòng căn đều theo bề rộng CHỮ đó, không chỉ theo khoảng co được: đo ~1.500 dòng trong PDF Word của
   8 tập hồ sơ + Nghị định 349 – chữ cuối được giữ lại (co khoảng trắng, tối đa 25%) khi phần tràn (dấu cách đủ rộng) ≤ ~1/3 bề rộng chữ; chữ ngắn
   ("tự", "và", "hệ") tràn quá thì Word đưa xuống dòng dù co 20% vẫn vừa. Trình duyệt co tới 25% (--jws), rồi fixJustify kiểm từng dòng:
   chữ cuối dòng Word không giữ → bọc dấu cách ngay trước nó trong span.jbk (word-spacing rất lớn) để trình duyệt ngắt tại đó (dấu cách
   cuối dòng bị bỏ nên không ảnh hưởng căn đều). span.jbk chỉ để hiển thị: bỏ khi lưu, khi chụp Hoàn tác, và dựng lại sau mỗi lần sửa. */
const JB_KEEP = 0.33, JB_PAD = 1.5; // chữ cuối dòng ở lại khi phần tràn ≤ 33% bề rộng chữ + 1,5 px (sai ~1% trên 1.900 dòng của 9 tệp)
const JB_PAD_LAST = 2.5; // dòng cuối đoạn: nới thêm 1 px (Tập 3: tràn 8,8 px với ngưỡng 8,4 px Word vẫn giữ chữ)
const jbSig = new WeakMap<HTMLElement, string>();
let jbEpoch = 0;
if (typeof document !== 'undefined' && document.fonts) document.fonts.addEventListener?.('loadingdone', () => { jbEpoch++; });
const spaceW = new Map<string, number>();
const jbSpace = (cs: CSSStyleDeclaration) => {
  const f = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
  let w = spaceW.get(f);
  if (w === undefined) { const cv = document.createElement('canvas').getContext('2d'); if (cv) { cv.font = f; w = cv.measureText(' ').width; } else w = parseFloat(cs.fontSize) * 0.25; spaceW.set(f, w); }
  return w;
};
/** bỏ các span.jbk trong root (bản sao để lưu/hoàn tác, hoặc trước khi tính lại) */
export function unwrapJbk(root: ParentNode) {
  root.querySelectorAll('span.jbk').forEach((x) => { const pa = x.parentNode; x.replaceWith(...Array.from(x.childNodes)); pa?.normalize(); });
}
type JWord = { l: number; r: number; t: number; b: number; sp: { node: Text; off: number } | null; cs: CSSStyleDeclaration; node: Text; off: number; len: number };
function jbWords(el: HTMLElement): JWord[] | null {
  const out: JWord[] = [];
  const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, { acceptNode: (n) => {
    if (n.nodeType === 1) { const e = n as HTMLElement; return e !== el && (e.matches('p, li, h1, h2, h3, h4, h5, h6, table, blockquote, .fn-ref') || e.contentEditable === 'false') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_SKIP; }
    return NodeFilter.FILTER_ACCEPT; } });
  let lastSp: { node: Text; off: number } | null = null, prevSpace = true, cur: JWord | null = null;
  const rg = document.createRange();
  for (let n = tw.nextNode(); n; n = tw.nextNode()) {
    const t = n as Text, s = t.data;
    if (!s) continue;
    const cs = getComputedStyle(t.parentElement!);
    const re = /[^ ]+| +/g; let m: RegExpExecArray | null;
    while ((m = re.exec(s))) {
      if (m[0][0] === ' ') { lastSp = { node: t, off: m.index + m[0].length - 1 }; prevSpace = true; cur = null; continue; }
      rg.setStart(t, m.index); rg.setEnd(t, m.index + m[0].length);
      const rs = rg.getClientRects(); if (!rs.length) continue;
      const a = rs[0], z = rs[rs.length - 1];
      if (rs.length > 1 && Math.abs(z.top - a.top) > 2) return null; // chữ dài tự gãy giữa chữ – bỏ qua đoạn
      if (prevSpace || !cur) { cur = { l: a.left, r: z.right, t: a.top, b: a.bottom, sp: lastSp, cs, node: t, off: m.index, len: m[0].length }; out.push(cur); prevSpace = false; }
      else { cur.r = Math.max(cur.r, z.right); cur.l = Math.min(cur.l, a.left); }
    }
  }
  return out;
}
export function fixJustify(el: HTMLElement) {
  // chữ ký: phông/cỡ/khoảng cách thừa hưởng, thụt dòng đầu, số/dấu đầu dòng (::before, kiểu nạp sau) đổi cũng phải tính lại
  const sig = () => { const c = getComputedStyle(el), bf = getComputedStyle(el, '::before'); return `${jbEpoch}|${el.clientWidth}|${c.fontFamily}|${c.fontSize}|${c.wordSpacing}|${c.letterSpacing}|${c.textIndent}|${bf.content}|${bf.width}|${bf.fontSize}|${el.innerHTML}`; };
  if (jbSig.get(el) === sig()) return;
  if (el.querySelector('span.jbk')) unwrapJbk(el);
  const z = el.offsetWidth ? el.getBoundingClientRect().width / el.offsetWidth : 1; // thu phóng: số đo khung chữ theo tỉ lệ màn hình
  const ecs = getComputedStyle(el);
  const right = el.getBoundingClientRect().right - ((parseFloat(ecs.paddingRight) || 0) + (parseFloat(ecs.borderRightWidth) || 0)) * z; // mép phải vùng chữ
  const skip = new Set<string>(); // chỗ ngắt làm cả chữ trước nó rơi xuống dòng (trình duyệt tính cả dấu cách rộng cuối dòng) – bỏ qua
  for (let guard = 0; guard < 60; guard++) {
    const ws = jbWords(el);
    if (!ws || ws.length < 3) break;
    let fixed = false;
    for (let i = 0, ls = 0; i < ws.length; i++) {
      const nx = ws[i + 1];
      const h = ws[i].b - ws[i].t;
      if (nx && nx.t < ws[i].t + h / 2) continue; // còn cùng dòng
      const last = !nx; // dòng cuối đoạn: không xét (trình duyệt tính lại dòng cuối sau đó, dễ đẩy cả chữ trước xuống)
      const L = ws.slice(ls, i + 1); ls = i + 1;
      if (L.length < 2) continue;
      const X = L[L.length - 1];
      if (!X.sp || skip.has('' + i)) continue;
      const S = jbSpace(X.cs) * z, A = (last ? right : X.r) - L[0].l;
      const sum = L.reduce((a, w) => a + (w.r - w.l), 0);
      const ov = sum + (L.length - 1) * S - A;
      if ((!last || ov > 0) && ov > JB_KEEP * (X.r - X.l) + (last ? JB_PAD_LAST : JB_PAD) * z) {
        const r = document.createRange(); r.setStart(X.sp.node, X.sp.off); r.setEnd(X.sp.node, X.sp.off + 1);
        const sp = document.createElement('span'); sp.className = 'jbk';
        try { r.surroundContents(sp); } catch { continue; }
        // chỗ ngắt cũ phía sau (tính với dòng trước khi đổi) không còn đúng: bỏ, các vòng sau tính lại
        el.querySelectorAll('span.jbk').forEach((x) => { if (x !== sp && sp.compareDocumentPosition(x) & Node.DOCUMENT_POSITION_FOLLOWING) { const pa = x.parentNode; x.replaceWith(...Array.from(x.childNodes)); pa?.normalize(); } });
        // chữ đứng trước (Y) phải còn ở dòng cũ; trình duyệt đôi khi tính cả dấu cách rộng cuối dòng → Y cũng xuống dòng: hoàn lại
        const Y = L[L.length - 2], yr = document.createRange(); yr.setStart(Y.node, Y.off); yr.setEnd(Y.node, Y.off + Y.len);
        const yt = Y.node.isConnected ? yr.getBoundingClientRect().top : NaN;
        if (!(Math.abs(yt - Y.t) < (Y.b - Y.t) / 2)) { const pa = sp.parentNode; sp.replaceWith(...Array.from(sp.childNodes)); pa?.normalize(); skip.add('' + i); continue; }
        fixed = true; break;
      }
    }
    if (!fixed) break;
  }
  jbSig.set(el, sig());
}
/** Kiểu giãn dòng của khối (data-lr): 'x' chính xác, 'a' tối thiểu, không có = bội số. CSS .ed dời chữ trong hộp dòng theo kiểu đó */
export function markLineRule(root: ParentNode) {
  root.querySelectorAll<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6').forEach((el) => {
    const v = el.style.lineHeight;
    const r = !v || /--lhf|^[\d.]+$|normal/.test(v) ? '' : /max\(/.test(v) ? 'a' : 'x';
    if ((el.dataset.lr ?? '') !== r) { if (r) el.dataset.lr = r; else delete el.dataset.lr; }
  });
}
/* Chia trang đo hộp dòng ở vị trí tự nhiên: tắt độ dời chữ trong dòng (.ed.lsh-off) suốt lúc đo – độ dời chỉ là vị trí vẽ chữ
   như Word (phần giãn bội số nằm dưới chữ, chính xác: chân chữ ở 80 %), không đổi chiều cao dòng. paginate chạy liền một mạch nên
   không thấy nhấp nháy. */
export function paginate(flow: HTMLElement, ed: HTMLElement, o: PaginateOpts): number {
  markLineRule(ed);
  const had = ed.classList.contains('lsh-off');
  ed.classList.add('lsh-off');
  try { return paginateIn(flow, ed, o); } finally { if (!had) ed.classList.remove('lsh-off'); }
}
function paginateIn(flow: HTMLElement, ed: HTMLElement, o: PaginateOpts): number {
  syncCspRules(ed);
  markJustify(ed);
  markBlankNumbered(ed);
  layoutTabs(ed);
  const sel = saveSel(ed);
  ed.querySelectorAll<HTMLElement>('[data-jw]').forEach((el) => { if (!el.querySelector('[data-jw]')) fixJustify(el); });
  // khổ trang theo section: trang đầu từng section (dựng dần khi gặp dấu ngắt section), hình học trang theo đó
  let starts: SecStart[] = [{ pg: 0, sec: 0 }];
  let G = pageGeo(o, starts);
  const Tsec = (pg: number, sec: number) => o.topAt?.(pg, sec) ?? o.secs?.[sec]?.t ?? o.top;
  const Bsec = (pg: number, sec: number) => o.bottomAt?.(pg, sec) ?? o.secs?.[sec]?.b ?? o.bottom;
  const T = (pg: number) => Tsec(pg, G.sec(pg)), B = (pg: number) => Bsec(pg, G.sec(pg));
  const usable = (pg: number) => G.h(pg) - T(pg) - B(pg);
  /** section sec bắt đầu ở trang pg (bỏ các mốc cũ từ section đó trở đi) */
  const startSec = (pg: number, sec: number) => { starts = starts.filter((x) => x.sec < sec && x.pg < pg).concat({ pg, sec }); G = pageGeo(o, starts); };
  let fr = flow.getBoundingClientRect();
  const z = fr.height / (flow.offsetHeight || 1) || 1;
  const Y0 = (el: Element) => (el.getBoundingClientRect().top - fr.top) / z; // tọa độ tự nhiên (đo)
  const Hh = (el: HTMLElement) => el.getBoundingClientRect().height / z;
  const mt = (el: HTMLElement) => parseFloat(getComputedStyle(el).marginTop) || 0;
  // khối cấp cao chứa phần bị sửa (phần chia trang cũ phía trên còn đúng)
  let fromTop: HTMLElement | null = o.from && ed.contains(o.from) && o.from !== ed ? o.from : null;
  while (fromTop && fromTop.parentElement !== ed) fromTop = fromTop.parentElement;
  const ovl0 = flow.querySelector<HTMLElement>(':scope > .pg-ovl');
  const incr = !!fromTop && !composing && !ed.querySelector(':scope > .pg-sp');
  // gỡ khoảng chia trang phía trên chỗ đang xem → trình duyệt tự cuộn bù (scroll anchoring): đo lại mép trên vùng chữ sau mỗi lần gỡ
  if (!incr) { clearPagination(ed); fr = flow.getBoundingClientRect(); }
  let mut = false;
  const sync = () => { if (mut) { mut = false; fr = flow.getBoundingClientRect(); } };
  const blocks = (Array.from(ed.children) as HTMLElement[]).filter((b) => !b.classList.contains('pg-gap') && getComputedStyle(b).position !== 'absolute');
  /* ---- chia lại từng phần: chọn đoạn cần chia, ghi nhận các khối đang bắt đầu trang (điểm hội tụ) ---- */
  const fi = incr ? blocks.indexOf(fromTop!) : -1;
  let toTop: HTMLElement | null = o.to && ed.contains(o.to) && o.to !== ed ? o.to : fromTop;
  while (toTop && toTop.parentElement !== ed) toTop = toTop.parentElement;
  const fiMax = incr ? Math.max(fi, toTop ? blocks.indexOf(toTop) : fi) : -1; // các khối fi..fiMax đã sửa: chia lại hết
  let i0 = 0;
  // khối ẩn hoàn toàn (đoạn trống có dấu đoạn ẩn – dùng để nhảy số danh sách) không chiếm chỗ: Word coi như không có, chuỗi
  // "đi cùng đoạn sau" đi xuyên qua nó
  const isHidden = (el: HTMLElement) => (el.classList.contains('hid') || (/^(UL|OL)$/.test(el.tagName) && !el.querySelector(':scope li:not(.hid)'))) && !!el.firstElementChild || el.classList.contains('hid');
  const isHeading = (el: HTMLElement) => /^H[1-6]$/.test(el.tagName) || el.dataset.keep === '1' || isHidden(el);
  const oldStart = new Map<HTMLElement, number>(); // khối bắt đầu trang ở lần chia trước (phía sau chỗ sửa) → số trang
  const prevRun = LAST.get(ed);
  const oldN = prevRun?.n ?? 1;
  const startsPage = (b: HTMLElement, prev: HTMLElement | undefined) => b.dataset.push === '1' || !!(prev?.classList.contains('brk') && prev.style.height);
  if (incr && fi >= 0) {
    // khối phía trước chỉ phụ thuộc khối sửa qua: đề mục giữ cùng đoạn sau (đẩy theo sang trang), dấu ngắt (cao theo lề trên khối sau)
    i0 = fi;
    while (i0 > 0 && (isHeading(blocks[i0 - 1]) || blocks[i0 - 1].classList.contains('brk'))) i0--;
    // vị trí hiện tại phía sau chỗ sửa đã dời theo phần vừa sửa → lấy số trang ghi lại ở lần chia trước
    if (prevRun) for (let i = fiMax + 1; i < blocks.length; i++) {
      const b = blocks[i], k = prevRun.start.get(b);
      if (k !== undefined && startsPage(b, blocks[i - 1])) oldStart.set(b, k);
    }
  }
  // thứ tự dấu ngắt section (section thứ s kết thúc ở dấu ngắt s) và trang đầu các section phía trên chỗ chia lại (không đổi)
  const secIdx = new Map<HTMLElement, number>();
  { let k = 0; for (const b of blocks) if (b.classList.contains('brk') && (b.dataset.brk ?? '').startsWith('sec')) secIdx.set(b, k++); }
  const oldStarts = prevRun?.starts ?? [{ pg: 0, sec: 0 }];
  const Gold = pageGeo(o, oldStarts);
  if (incr && i0 > 0) {
    let before = 0; for (let k = 0; k < i0; k++) if (secIdx.has(blocks[k])) before++;
    starts = oldStarts.filter((x) => x.sec <= before); G = pageGeo(o, starts);
  }
  const lateParity = incr ? blocks.map((b, i) => (b.classList.contains('brk') && /^sec-(even|odd)$/.test(b.dataset.brk ?? '') ? i : -1)).filter((i) => i >= 0) : [];
  const cleared = new Set<HTMLElement>(), inner = new Set<HTMLElement>();
  /** gỡ khoảng đẩy của chính khối (lề trên) và chiều cao dấu ngắt – trước khi đo vị trí khối */
  const clearOwn = (b: HTMLElement) => {
    if (cleared.has(b)) return; cleared.add(b);
    if (b.dataset.push) { b.style.marginTop = b.dataset.omt ?? ''; delete b.dataset.push; delete b.dataset.omt; mut = true; }
    if (b.classList.contains('brk') && b.style.height) { b.style.height = ''; mut = true; }
  };
  /** gỡ khoảng chia trang bên trong khối (khoảng trong đoạn, hàng trống của bảng, đoạn con bị đẩy) */
  const clearInner = (b: HTMLElement) => {
    if (inner.has(b)) return; inner.add(b);
    b.querySelectorAll<HTMLElement>('[data-push]').forEach((x) => { x.style.marginTop = x.dataset.omt ?? ''; delete x.dataset.push; delete x.dataset.omt; mut = true; });
    b.querySelectorAll<HTMLElement>('[data-tbq]').forEach((x) => { untbq(x); mut = true; });
    b.querySelectorAll<HTMLElement>('[data-pgva]').forEach((x) => { delete x.dataset.pgva; mut = true; });
    const gaps = b.querySelectorAll<HTMLElement>('.pg-gap');
    if (gaps.length) {
      mut = true; const parents = new Set<Node>(); gaps.forEach((g) => { if (g.parentNode && !g.classList.contains('pg-gap-tr')) parents.add(g.parentNode); g.remove(); }); parents.forEach((p) => p.normalize()); }
  };
  /** khối b (chưa gỡ khoảng bên trong) theo kế hoạch mới bắt đầu trang pg – như bố cục cũ thì phần sau giữ nguyên, dời d trang */
  let conv: { i: number; d: number; dy: number } | null = null;
  const converges = (i: number, b: HTMLElement, pg: number): boolean => {
    if (!incr || i <= fiMax || inner.has(b) || !oldStart.has(b)) return false;
    const d = pg - oldStart.get(b)!;
    if (d && lateParity.some((k) => k > i) && d % 2) return false;
    for (let k = oldStart.get(b)!; k < oldN + 1; k++) { const sk = Gold.sec(k); if (Math.abs(Tsec(k, sk) - Tsec(k + d, sk)) > 0.01 || Math.abs(Bsec(k, sk) - Bsec(k + d, sk)) > 0.01) return false; }
    if (G.sec(pg) !== Gold.sec(oldStart.get(b)!)) return false;
    // phần sau giữ nguyên: dời đúng độ chênh mép trên trang (khổ trang các trang sau như cũ)
    conv = { i, d, dy: G.top(pg) - Gold.top(oldStart.get(b)!) };
    return true;
  };
  /** chia lại từng phần: gỡ khoảng chia trang cũ theo lô, tới trước khối có thể hội tụ kế tiếp (mỗi lần gỡ rồi đo là một lần
      trình duyệt dựng lại bố cục cả tài liệu – gỡ từng khối một trên tài liệu vài trăm trang rất chậm) */
  const isCand = (j: number) => j > fiMax && oldStart.has(blocks[j]);
  const prep = (i: number) => {
    if (!incr || cleared.has(blocks[i])) return;
    if (isCand(i)) { clearOwn(blocks[i]); return; } // khối có thể hội tụ: chỉ gỡ lề đẩy của nó, phần sau chưa động tới
    for (let j = i; j < blocks.length && !isCand(j); j++) { clearOwn(blocks[j]); clearInner(blocks[j]); }
  };
  const splittable = (el: HTMLElement) => !composing && !(el.tagName === 'TABLE' || el.classList.contains('cols') || el.classList.contains('brk') || el.classList.contains('chart') || el.querySelector('table'));

  /* ---- pha 1: đo và lập kế hoạch ---- */
  const ops: PlanOp[] = [];
  const pushOps = new Map<HTMLElement, PlanOp & { kind: 'push' }>();
  let shift = 0; // tổng độ dời đã lên kế hoạch phía trên vị trí đang xét
  const vTop: number[] = []; // tọa độ ảo mép trên từng khối (lúc xét khối đó)
  /** lề trên thực tế của khối: lề trên của nó gộp với lề dưới khối liền trước (trình duyệt gộp lề) – đẩy thêm d thì lề mới
      phải là max(hai lề) + d, không phải lề trên + d (thiếu đúng phần lề dưới khối trước: 4 px mỗi lần đẩy đoạn) */
  const mtEff = (el: HTMLElement) => {
    const m = mt(el), pv = el.previousElementSibling as HTMLElement | null;
    if (!pv || pv.classList.contains('pg-gap') || pv.tagName === 'TABLE') return m;
    const pcs = getComputedStyle(pv);
    if (pcs.display !== 'block' && pcs.display !== 'list-item' || pcs.position === 'absolute' || pcs.float !== 'none') return m;
    return Math.max(m, parseFloat(pcs.marginBottom) || 0);
  };
  const planPush = (el: HTMLElement, from: number, target: number) => {
    const d = target - from;
    if (Math.abs(d) <= 0.5) return;
    const cur = pushOps.get(el);
    if (cur) { cur.margin += d; cur.target = target; } else { const op = { kind: 'push' as const, el, margin: mtEff(el) + d, target }; pushOps.set(el, op); ops.push(op); }
    shift += d;
  };
  /** nửa khoảng giãn dòng phía trên khung chữ của dòng L trong khối el (khung chữ đo được thấp hơn hộp dòng đúng chừng đó) */
  const leadOf = (el: HTMLElement, L: Line) => Math.max(0, ((parseFloat(getComputedStyle(el).lineHeight) || 0) - (L.bottom - L.top)) / 2);
  /** Lên kế hoạch chèn khoảng trống trước dòng lines[k] (tọa độ đo) để phần còn lại sang đầu trang sau */
  const planSplit = (el: HTMLElement, lines: Line[], k: number): boolean => {
    const L = lines[k];
    const vt = L.top + shift;
    const pgv = G.at(vt);
    const target = G.top(pgv + 1) + T(pgv + 1);
    const pos = positionOfLine(el, L.top, fr, z);
    if (!pos) return false;
    const node = pos.node;
    const ownerEl = (node.nodeType === 3 ? node.parentElement : (node as HTMLElement).parentElement)?.closest(BLOCK_OWNER) as HTMLElement | null;
    const owner = ownerEl && el.contains(ownerEl) && ownerEl !== el ? ownerEl : el;
    const ol = owner === el ? lines : linesOf(owner, fr, z);
    const kOwner = ol.findIndex((x) => Math.abs(x.top - L.top) < 1);
    // mục danh sách: dòng mồ côi/góa đã xét theo từng mục ở vòng ngoài (theo w:widowControl) – ở đây chỉ đẩy khi ngắt ngay dòng đầu
    const wcO = owner.tagName !== 'LI' && (owner.dataset.wc ?? el.dataset.wc) !== '0';
    if (kOwner <= 0 || (kOwner === 1 && wcO)) {
      // dòng đầu của đoạn con (hoặc chỉ 1 dòng ở lại) → đẩy cả đoạn con; nếu đoạn con là chính khối thì vòng ngoài xử lý
      if (owner === el) return false;
      planPush(owner, Y0(owner) + shift, target);
      return true;
    }
    if (wcO && ol.length - kOwner === 1 && kOwner >= 3) return planSplit(el, lines, k - 1);
    // Word đặt HỘP DÒNG (không phải khung chữ) sát lề trên trang mới: khung chữ thấp hơn nửa khoảng giãn
    // khoảng cách hai dòng liền trên cho biết hộp dòng thật (thẻ đoạn có thể mang cỡ chữ nhỏ – strut – nên line-height tính ra thấp hơn)
    const pitch = ol[kOwner].top - ol[kOwner - 1].top;
    const tg = target + Math.max(leadOf(owner, L), pitch > 0 && pitch < 3 * (L.bottom - L.top) ? (pitch - (L.bottom - L.top)) / 2 : 0);
    const height = Math.max(0, tg - vt);
    ops.push({ kind: 'gap', node, offset: pos.offset, height, target: tg });
    shift += height;
    return true;
  };
  /* Bảng vắt qua mép trang như Word: hàng cho phép ngắt (mặc định; không có w:cantSplit) chia theo dòng chữ trong từng ô –
     phần còn lại của ô chạy tiếp ở đầu trang sau; hàng "không cho ngắt qua trang", hàng có ô gộp dọc, hàng tiêu đề thì cả hàng
     sang trang sau. Hàng tiêu đề (w:tblHeader – các hàng đầu bảng) lặp lại ở đầu mỗi trang bảng chạy tiếp. Trả về false khi
     ngay hàng đầu (hoặc hàng ngay sau hàng tiêu đề) không vừa → đẩy cả bảng. */
  const reps: { table: HTMLTableElement; hdr: HTMLTableRowElement[]; pg: number }[] = [];
  const bands: { grp: number; table: HTMLTableElement; row: HTMLTableRowElement; pg: number; hdr: boolean }[] = [];
  let grpSeq = 0;
  const CELL_BLOCK = 'p, li, h1, h2, h3, h4, h5, h6, .caption';
  const cellOwners = (c: HTMLTableCellElement) => Array.from(c.querySelectorAll<HTMLElement>(CELL_BLOCK)).filter((e) => e.closest('td, th') === c && !e.querySelector(CELL_BLOCK));
  /** Lên kế hoạch ngắt một hàng qua (các) trang theo dòng chữ trong từng ô. false: không dòng nào của hàng vừa trang hiện tại */
  const splitRow = (t: HTMLTableElement, row: HTMLTableRowElement, pg0: number, hdrH: number, hdr: HTMLTableRowElement[], force = false, keepFit = false): boolean => {
    const grp = ++grpSeq;
    const pend: { op: PlanOp; pg: number; ci: number }[] = [];
    let anyFit = false, oldMax = -Infinity, newMax = -Infinity;
    const pages = new Set<number>();
    const cellMax = new Map<HTMLElement, number>(); // đáy chữ mới từng ô (tọa độ ảo)
    const vaCells: HTMLElement[] = [], vpads: PlanOp[] = [];
    const undoVa = () => { for (const c of vaCells) delete c.dataset.pgva; };
    const rowB0 = Y0(row) + shift + Hh(row);
    Array.from(row.cells).forEach((cell, ci) => {
      const ccs = getComputedStyle(cell);
      const padT = (parseFloat(ccs.paddingTop) || 0) + (parseFloat(ccs.borderTopWidth) || 0);
      // Word: dòng ở lại trang chỉ khi cả lề dưới ô và viền dưới của hàng còn nằm trong lề trang (không cho vượt dù nửa điểm ảnh)
      const padB = (parseFloat(ccs.paddingBottom) || 0) + (parseFloat(ccs.borderBottomWidth) || 0) / 2;
      let cs = 0; // độ dời riêng của ô này
      const owners = cellOwners(cell);
      // Word: ô căn giữa/căn dưới của hàng bị ngắt qua trang – nội dung vừa phần trang trên thì căn trong PHẦN ĐÓ (không căn theo cả
      // hàng trải hai trang); không vừa thì chạy như căn trên. Ép căn trên (data-pgva) rồi đệm đầu ô bằng khối float.
      const va = ccs.verticalAlign;
      if (va === 'middle' || va === 'bottom') {
        cell.dataset.pgva = '1'; vaCells.push(cell);
        const cTop = Y0(cell) + padT;
        let cBot = -Infinity;
        for (const ow of owners) cBot = Math.max(cBot, Y0(ow) + Hh(ow) + Math.max(0, parseFloat(getComputedStyle(ow).marginBottom) || 0));
        if (!owners.length) { const ls = linesOf(cell, fr, z); if (ls.length) cBot = ls[ls.length - 1].bottom; }
        const rTop = Y0(row) + shift, pgT = G.at(rTop);
        const avail = G.top(pgT) + G.h(pgT) - B(pgT) - (rTop + Y0(cell) - Y0(row)) - padT - padB - 0.5;
        const ch = cBot - cTop;
        if (isFinite(ch) && ch > 0 && ch <= avail) {
          const off = va === 'middle' ? (avail - ch) / 2 : avail - ch;
          // khối đệm là float đầu ô: dòng đầu của đoạn đầu ô bắt đầu ngay dưới float, lề trên của đoạn nằm khuất dưới float →
          // cộng lề trên đó vào khối đệm, không thì chữ cao hơn Word đúng bằng khoảng cách trước đoạn
          const m1 = owners.length ? Math.max(0, mt(owners[0])) : 0;
          if (off > 0.3) { vpads.push({ kind: 'rpad', cell, height: off + m1, first: true }); cs = off; }
        }
      }
      for (const ow of owners.length ? owners : [cell]) {
        let ls = linesOf(ow, fr, z);
        // đoạn trống (chỗ ký tên, dòng cách) không có dòng chữ: cả đoạn là một dòng
        if (!ls.length && ow !== cell) { const y = Y0(ow), h = Hh(ow); if (h > 0.5) ls = [{ top: y, bottom: y + h }]; }
        let pushed = ow === cell; // ô không có đoạn: không đẩy được cả ô → chèn khoảng trống trước dòng
        // khung chữ đo được thấp hơn hộp dòng (nửa khoảng giãn dòng ở dưới) – Word xét cả hộp dòng
        const ocs = getComputedStyle(ow);
        const lhpx = parseFloat(ocs.lineHeight) || 0;
        // dòng cuối của đoạn: Word chỉ để lại trang khi cả khoảng cách sau đoạn còn vừa
        const after = ow === cell ? 0 : Math.max(0, parseFloat(ocs.marginBottom) || 0);
        for (let j = 0; j < ls.length; j++) {
          const L = ls[j];
          oldMax = Math.max(oldMax, L.bottom + shift);
          const vt = L.top + shift + cs, vb = L.bottom + shift + cs;
          const pgL = G.at(vt);
          const lim = G.top(pgL) + G.h(pgL) - B(pgL);
          const lead = Math.max(0, (lhpx - (L.bottom - L.top)) / 2);
          // dòng của Word cao hơn dòng của trình duyệt ~0,01 px (làm tròn đơn vị nội bộ) → tới cuối trang Word thấp hơn ~0,4 px:
          // trừ phần dồn đó khi xét dòng sát lề dưới (đo trên PDF Word: bảng dài vài chục trang mới khớp từng trang)
          const wDrift = (vb - G.top(pgL) - T(pgL)) * W_DRIFT;
          if (vb + lead + (j === ls.length - 1 ? after : 0) + padB <= lim - wDrift && vt <= lim) { if (pgL === pg0) anyFit = true; newMax = Math.max(newMax, vb); continue; }
          const target = G.top(pgL + 1) + T(pgL + 1) + hdrH + padT;
          let d: number;
          if (j === 0 && !pushed) { // dòng đầu của đoạn: đẩy cả đoạn
            // trong ô bảng Word GIỮ khoảng cách trước của đoạn sang đầu phần nối ở trang sau (thân bài thì bỏ) – đo trên PDF Word:
            // "+ Đơn vị 2" (trước 6 pt) ở phần nối thấp hơn dòng nối của ô bên cạnh đúng 8 px
            const m0 = mt(ow), tgt = target + Math.max(0, m0);
            const y = Y0(ow) + shift + cs; d = tgt - y;
            if (d <= 0.5) { newMax = Math.max(newMax, vb); continue; }
            pend.push({ op: { kind: 'push', el: ow, margin: mtEff(ow) + d, target: tgt, grp, cell, m0, pg: pgL }, pg: pgL, ci });
            pushed = true;
          } else {
            const pos = positionOfLine(ow, L.top, fr, z);
            if (!pos) { newMax = Math.max(newMax, vb); continue; }
            const tg = target + lead;
            d = Math.max(0, tg - vt);
            pend.push({ op: { kind: 'gap', node: pos.node, offset: pos.offset, height: d, target: tg, grp, cell, pg: pgL }, pg: pgL, ci });
          }
          cs += d; pages.add(pgL);
          newMax = Math.max(newMax, vb + d); cellMax.set(cell, Math.max(cellMax.get(cell) ?? -Infinity, vb + d));
        }
      }
    });
    if (!anyFit && !force) { undoVa(); return false; }
    // mọi dòng của các ô đều còn vừa trang (hàng chỉ "tràn" theo ước lượng vị trí từ các hàng ngắt phía trên): giữ hàng tại chỗ,
    // không đẩy cả hàng sang trang sau – Word cũng để hàng chạy tiếp ngay dưới phần đuôi của hàng trước
    if (!pend.length) { undoVa(); return keepFit && anyFit; }
    pend.sort((a, b) => a.pg - b.pg || a.ci - b.ci);
    for (const x of pend) ops.push(x.op);
    ops.push(...vpads);
    for (const pg of pages) { bands.push({ grp, table: t, row, pg, hdr: hdrH > 0 }); if (hdrH > 0) reps.push({ table: t, hdr, pg: pg + 1 }); }
    shift += Math.max(0, newMax - oldMax); // hàng cao thêm theo ô dời nhiều nhất
    // Word: phần nối của hàng có chiều cao tối thiểu (trHeight atLeast) cao ít nhất bằng chiều cao đó (đo PDF Word Tập 3/6:
    // phần nối một dòng cao đúng 390 twip tính từ viền hàng tiêu đề) – phần nối thấp hơn thì đệm thêm cuối ô cao nhất
    const hmin = +(row.dataset.hmin ?? 0) - +(row.dataset.hbw ?? 0);
    if (hmin > 0 && pages.size && cellMax.size) {
      const pgN = Math.max(...pages) + 1;
      const contTop = G.top(pgN) + T(pgN) + hdrH;
      const rowB = rowB0 + Math.max(0, newMax - oldMax);
      const extra = contTop + hmin - rowB;
      if (extra > 0.3) {
        let best: HTMLElement | null = null, bv = -Infinity;
        for (const [c, v] of cellMax) if (v > bv) { bv = v; best = c; }
        if (best) { ops.push({ kind: 'rpad', cell: best, height: extra }); shift += extra; }
      }
    }
    return true;
  };
  /** Word: hàng có chiều cao tối thiểu (w:trHeight atLeast) không ngắt khi phần trang còn lại thấp hơn chiều cao đó – cả hàng sang trang sau
      (đo trên PDF Word Tập 7: hàng cao tối thiểu 37 pt ở cuối trang còn ~36 pt, dòng đầu vừa mà Word vẫn đẩy cả hàng) */
  const minHNoSplit = (r: HTMLTableRowElement, room: number) => !!r.dataset.hmin && room < +r.dataset.hmin;
  const splitTable = (t: HTMLTableElement): boolean => {
    const rows = Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap'));
    if (!rows.length) return false;
    // hàng tiêu đề lặp lại: các hàng đầu bảng có mọi ô đánh dấu tiêu đề (w:tblHeader) hoặc nằm trong thead
    let hn = 0; while (hn < rows.length && (rows[hn].parentElement?.tagName === 'THEAD' || (rows[hn].cells.length > 0 && Array.from(rows[hn].cells).every((c) => c.dataset.hdr === '1')))) hn++;
    if (hn >= rows.length) hn = 0;
    const hdr = rows.slice(0, hn);
    // không ngắt giữa các hàng tiêu đề. Ngay sau hàng tiêu đề thì Word cho ngắt (đề mục "giữ với đoạn sau" + hàng tiêu đề ở cuối
    // trang, trang sau lặp tiêu đề rồi tới hàng 1) – trừ khi bảng đã đứng đầu trang (trang chỉ có hàng tiêu đề)
    const atPageTop = (y: number) => { const pg = G.at(y); return y <= G.top(pg) + T(pg) + 1; };
    const okBefore = rows.map((_, i) => i > hn || i === 0 || (i === hn && !atPageTop(Y0(rows[0]) + shift) && !(o.compat15 && rows[i].dataset.nosplit === '1'))); // Word 2013+: hàng đầu "không cho ngắt" không vừa: Word đưa cả hàng tiêu đề sang trang
    const covered = rows.map(() => false); // hàng nằm trong ô gộp dọc của hàng trên
    rows.forEach((r, ri) => Array.from(r.cells).forEach((c) => { for (let k = 1; k < (c.rowSpan || 1); k++) if (ri + k < rows.length) { okBefore[ri + k] = false; covered[ri + k] = true; } }));
    const spans = rows.map((r) => Array.from(r.cells).some((c) => (c.rowSpan || 1) > 1));
    const splitOk = (ri: number) => ri >= hn && rows[ri].dataset.nosplit !== '1' && !spans[ri] && !covered[ri] && !composing;
    const top0 = rows.map((r) => Y0(r)), hgt = rows.map((r) => Hh(r));
    const hdrH = hn ? hgt.slice(0, hn).reduce((a, b) => a + b, 0) : 0;
    const pgT = G.at(top0[0] + shift);
    for (let ri = 0; ri < rows.length; ri++) {
      const vt = top0[ri] + shift, vb = vt + hgt[ri];
      const pgR = G.at(vt);
      const lim = G.top(pgR) + G.h(pgR) - B(pgR);
      if (vb <= lim + (rows[ri].dataset.nosplit === '1' ? -1 : 0.5 - (vb - G.top(pgR) - T(pgR)) * W_DRIFT * 2) && vt <= lim) continue; // hàng không cho ngắt: Word cần dư ~1 px
      // hàng được phép ngắt qua trang (như Word mặc định): chia theo dòng trong ô
      if (splitOk(ri) && !minHNoSplit(rows[ri], lim - vt) && vt <= lim && splitRow(t, rows[ri], pgR, hdrH, hdr, false, true)) continue;
      let k = ri; while (k > 0 && !okBefore[k]) k--;
      if (k === 0) return false;
      const vtk = top0[k] + shift; const pgk = G.at(vtk);
      if (vtk <= G.top(pgk) + T(pgk) + (pgk > pgT ? hdrH : 0) + 1) { // hàng đã ở đầu trang mà vẫn cao hơn trang
        // (như Word: hàng "không cho ngắt" mà cao hơn cả trang thì vẫn phải ngắt)
        // (hàng có ô gộp dọc cũng vậy – Word ngắt cả ô gộp qua trang)
        if (k >= hn && !covered[k] && !composing && splitRow(t, rows[k], pgk, hdrH, hdr)) { ri = k; continue; }
        // nhóm hàng gộp dọc cao hơn phần trang còn lại kể cả khi đứng đầu trang (hay gặp ở trang ngang): như Word, ngắt giữa
        // các hàng của ô gộp – chữ trong các ô riêng của hàng này sang trang sau (ô gộp chạy tiếp qua trang)
        if (ri > k && covered[ri] && rows[ri].dataset.nosplit !== '1' && !composing) splitRow(t, rows[ri], pgR, hdrH, hdr, true);
        continue;
      }
      const target = G.top(pgk + 1) + T(pgk + 1) + hdrH;
      const height = target - vtk;
      if (height > 0.5) { ops.push({ kind: 'trgap', row: rows[k], height, target }); shift += height; if (hn) reps.push({ table: t, hdr, pg: pgk + 1 }); }
      // hàng sang trang mới mà vẫn cao hơn cả trang (kể cả hàng "không cho ngắt", như Word): ngắt tiếp ngay tại chỗ mới
      if (hgt[k] > usable(pgk + 1) - hdrH + 0.5 && k >= hn && !covered[k] && !composing) splitRow(t, rows[k], pgk + 1, hdrH, hdr);
      ri = k;
    }
    return true;
  };
  /** đáy thấp nhất (so với mép trên khối) của các đối tượng neo bao chữ trong khối: float vuông/khít/xuyên, khối Trên và dưới */
  const objBottom = (el: HTMLElement): number => {
    if (el.tagName === 'TABLE' || el.classList.contains('brk') || el.classList.contains('cols')) return 0;
    let b = 0; const top = Y0(el);
    el.querySelectorAll<HTMLElement>('img[data-anc], .wsh[data-anc]').forEach((o) => {
      const w = o.dataset.wrap; if (!w || w === 'front' || w === 'behind' || o.parentElement?.closest('.wsh, table')) return;
      const r = o.getBoundingClientRect(); if (!r.height) return;
      b = Math.max(b, (r.bottom - fr.top) / z - top);
    });
    return b;
  };
  /* Word: ảnh/hình "Trên và dưới" neo ở ĐẦU đoạn, độ lệch 0 so với đoạn – Word đặt hình đúng đỉnh đoạn (sau khoảng cách đoạn), nhưng
     dòng CUỐI của đoạn liền trước (hộp dòng kéo dài hết khoảng cách đoạn chạm đỉnh hình) bị coi là vướng hình và đẩy xuống DƯỚI hình:
     trên hình trống một dòng + khoảng cách, rồi hình, rồi dòng cuối đoạn trước, rồi khoảng cách, rồi chữ đoạn neo (đo trên PDF Word,
     tệp mẫu 03 trang 2). Dựng lại không dời nút DOM: khoảng trống trước dòng cuối đoạn trước (cao = dòng + khoảng cách + hình), kéo hình
     lên đúng chỗ cũ bằng lề âm, và chừa một dòng + khoảng cách trước chữ của đoạn neo. Trả về phần cao thêm của đoạn neo. */
  const tbUndo = new Map<HTMLElement, () => void>();
  const planTopBottom = (el: HTMLElement, i: number, y: number, pg: number, limit: number, atTop: boolean): number => {
    if (atTop || i === 0 || composing || tbUndo.has(el) || !/^(P|LI|H[1-6])$/.test(el.tagName)) return 0;
    let first: HTMLElement | null = null;
    for (const n of Array.from(el.childNodes)) {
      if (n.nodeType === 3) { if ((n as Text).data.replace(/[\u200B\s]/g, '')) return 0; continue; }
      if (n.nodeType !== 1 || (n as HTMLElement).classList.contains('pg-gap')) continue;
      first = n as HTMLElement; break;
    }
    if (!first || first.dataset.wrap !== 'topBottom' || !first.dataset.anc) return 0;
    let anc: { vr?: string; y?: number; va?: string } = {}; try { anc = JSON.parse(first.dataset.anc); } catch { return 0; }
    if ((anc.vr ?? 'paragraph') !== 'paragraph' || anc.va || Math.abs(anc.y ?? 0) > 1) return 0;
    const prev = blocks[i - 1];
    if (!/^(P|LI|H[1-6])$/.test(prev.tagName) || isHidden(prev) || prev.classList.contains('brk')) return 0;
    const pl = linesOf(prev, fr, z); if (!pl.length) return 0;
    const L = pl[pl.length - 1]; const vA = L.top + shift;
    if (G.at(vA) !== pg) return 0;
    const lead = leadOf(prev, L);
    const dLine = y - vA + lead; // từ đỉnh hộp dòng cuối đoạn trước tới đỉnh đoạn neo = cao dòng + khoảng cách đoạn
    const lh = L.bottom - L.top;
    if (dLine < lh - 0.5 || dLine > lh + 60) return 0;
    const pr = first.getBoundingClientRect(); const pcs = getComputedStyle(first);
    const m0 = parseFloat(pcs.marginTop) || 0;
    const Hp = pr.height / z + Math.max(0, m0) + (parseFloat(pcs.marginBottom) || 0);
    if (Hp <= 0 || y + Hp + dLine > limit + 0.5) return 0; // hình + dòng không vừa trang: để luật đẩy đoạn/chia dòng xử lý
    const posA = positionOfLine(prev, L.top, fr, z); if (!posA) return 0;
    const L0 = linesOf(el, fr, z).find((l) => l.top >= (pr.bottom - fr.top) / z - 1); if (!L0) return 0; // dòng chữ đầu dưới hình
    // khoảng trống G1 trước dòng cuối đoạn trước; ảnh kéo lên G1 (vị trí tương đối) và không chiếm chỗ (lề dưới âm Hp) → chữ của đoạn neo
    // bắt đầu ngay đỉnh đoạn = dưới dòng cuối đoạn trước + khoảng cách đoạn; phần cao thêm của cả hai đoạn = E = dòng + khoảng cách
    const G1 = dLine + Hp, E = dLine;
    const opA: PlanOp = { kind: 'gap', node: posA.node, offset: posA.offset, height: G1, target: vA + G1 };
    const opT: PlanOp = { kind: 'tbq', el: first, dy: G1, mb: (parseFloat(pcs.marginBottom) || 0) - Hp };
    ops.push(opA, opT);
    shift += E;
    tbUndo.set(el, () => { for (const o of [opA, opT]) { const k = ops.indexOf(o); if (k >= 0) ops.splice(k, 1); } shift -= E; });
    return E;
  };
  /** Word giữ hình bao chữ cùng trang với KÝ TỰ NEO: đoạn ngắt từ dòng L mà ký tự neo gốc (anc.ao = số ký tự trước neo, docx-read) nằm
      từ L trở đi → hình (đặt theo đỉnh đoạn) và neo khác trang → Word đưa cả đoạn sang trang sau (tệp mẫu 03: hộp văn bản neo cuối đoạn) */
  const ancAfterSplit = (el: HTMLElement, L: Line): boolean => {
    if (!/^(P|H[1-6])$/.test(el.tagName)) return false;
    let ao = -1;
    el.querySelectorAll<HTMLElement>(':scope > img[data-anc], :scope > .wsh[data-anc]').forEach((o) => {
      if (!/^(square|tight|through|topBottom)$/.test(o.dataset.wrap ?? '')) return;
      try { const a = JSON.parse(o.dataset.anc ?? '{}'); if (typeof a.ao === 'number') ao = Math.max(ao, a.ao); } catch { /* bỏ qua */ }
    });
    if (ao < 0) return false;
    const pos = positionOfLine(el, L.top, fr, z); if (!pos) return false;
    let n = 0;
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, { acceptNode: (t) => (t.parentElement?.closest('[data-anc], .pg-gap') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
    for (let t = w.nextNode(); t; t = w.nextNode()) {
      if (t === pos.node) return ao >= n + Math.max(0, pos.offset);
      if (pos.node.compareDocumentPosition(t) & Node.DOCUMENT_POSITION_FOLLOWING) return ao >= n;
      n += (t as Text).data.length;
    }
    return false;
  };
  let guard = 0;
  const retried = new Set<HTMLElement>();
  for (let i = i0; i < blocks.length && guard++ < 5000; i++) {
    const el = blocks[i];
    prep(i); sync();
    const y = Y0(el) + shift;
    vTop[i] = y;
    const pg = G.at(y);
    const pageTop = G.top(pg);
    const limit = pageTop + G.h(pg) - B(pg);
    const brk = el.dataset.brk;
    if (brk === 'sec-cont' && el.classList.contains('brk')) startSec(pg + 1, (secIdx.get(el) ?? 0) + 1); // section liền: khổ mới từ trang sau
    if (el.classList.contains('brk') && brk && brk !== 'sec-cont' && brk !== 'col') {
      let target = pg + 1;
      if (brk === 'sec-even' || brk === 'sec-odd') {
        const want = brk === 'sec-even' ? 0 : 1;
        while ((target + o.startNum) % 2 !== want) target++;
      }
      // lề đối xứng: trang có số lẻ là trang phải (trang thứ 1, 3, 5… của tờ in) – section đánh số lại mà rơi sai phía thì chừa một trang trắng
      if (brk === 'sec-next' && o.mirror) {
        const n = o.secRestart?.((secIdx.get(el) ?? 0) + 1);
        if (n != null) while (((target + o.startNum) % 2 === 1) !== (n % 2 === 1)) target++;
      }
      if (brk.startsWith('sec')) startSec(target, (secIdx.get(el) ?? 0) + 1); // trang sau dấu ngắt: khổ giấy, lề của section mới
      const next = blocks[i + 1];
      const goal = G.top(target) + T(target);
      const h0 = Hh(el);
      const height = Math.max(0, goal - y - (next ? mt(next) : 0));
      ops.push({ kind: 'brk', el, height, goal, next });
      // khối sau dấu ngắt đứng đúng ở goal. Không lấy height − h0: dấu ngắt rỗng để lề dưới đoạn trước và lề trên khối sau
      // gộp xuyên qua nó (trình duyệt gộp lề) – khi có chiều cao thì hết gộp, mọi khối sau dời thêm đúng phần lề đã gộp
      shift = next ? goal - Y0(next) : shift + height - h0;
      continue;
    }
    // "Ngắt trang trước": Word BỎ khoảng cách trước đoạn ở đầu trang mới như đoạn tự trôi sang trang (đo trên PDF Word: Tập 1 v44
    // compat 15 trang 9, 137 và tệp thử compat 14 – dòng đầu sát lề trên, không cách 6 pt)
    const atTop = y <= pageTop + T(pg) + 1;
    if (atTop && y >= pageTop + T(pg) - 1 && converges(i, el, pg)) break; // đã sát lề trên trang như cũ: phần sau không đổi
    const pbb = el.dataset.pbb === '1' && !atTop;
    const inGap = y > pageTop + G.h(pg) - B(pg);
    const pushWhole = () => {
      const prev = blocks[i - 1];
      const target = G.top(pg + 1) + T(pg + 1);
      tbUndo.get(el)?.(); tbUndo.delete(el); // đoạn sang trang: bỏ cách dựng "ảnh Trên và dưới đẩy dòng cuối đoạn trước"

      if (!pbb && prev && isHeading(prev) && G.at(vTop[i - 1]) === pg && vTop[i - 1] > pageTop + T(pg) + 1) {
        // chuỗi đoạn "đi cùng đoạn sau" liền nhau (đề mục II → mục 1 → dòng dẫn): Word đưa cả chuỗi sang trang sau
        let k = i - 1;
        // khối ẩn (display:none) không có tọa độ thật – đi xuyên qua, không xét vị trí
        while (k > 0 && isHeading(blocks[k - 1]) && !blocks[k - 1].classList.contains('brk') && (isHidden(blocks[k - 1]) || (G.at(vTop[k - 1]) === pg && vTop[k - 1] > pageTop + T(pg) + 1))) k--;
        while (k < i - 1 && isHidden(blocks[k])) k++; // khối đầu chuỗi phải là khối thật (đẩy khối ẩn không dời gì)
        planPush(blocks[k], vTop[k], target); return;
      }
      planPush(el, y, target);
    };
    if (pbb || inGap) {
      const was = pushOps.get(el)?.target;
      pushWhole();
      const own = pushOps.get(el);
      if (own && own.target !== was && converges(i, el, pg + 1)) break; // sang đầu trang sau như bố cục cũ
      if (incr) { clearInner(el); sync(); }
      // khối dài (danh sách, đoạn nhiều trang) vừa sang trang mới vẫn phải chia tiếp theo dòng → xét lại khối này một lần
      // (bảng cũng vậy: sang trang mới rồi vẫn có thể cao hơn trang → chia tiếp theo hàng)
      if ((splittable(el) || el.tagName === 'TABLE') && !retried.has(el)) { retried.add(el); i--; }
      continue;
    }
    if (incr) { clearInner(el); sync(); }
    // đối tượng neo bao chữ (vuông/khít/xuyên/trên-dưới) trong đoạn mà đáy vượt lề dưới trang: Word đưa cả đoạn (cùng đối tượng)
    // sang trang sau (đo trên PDF Word, tệp mẫu 03: hộp văn bản bao chữ hình vuông cuối trang 2 → đầu trang 3)
    const ob = objBottom(el);
    if (ob > 0 && !atTop && y + ob > limit + 0.5 && ob <= usable(pg + 1) + 0.5) { pushWhole(); if (splittable(el) && !retried.has(el)) { retried.add(el); i--; } continue; }
    const h = Hh(el) + planTopBottom(el, i, y, pg, limit, atTop);
    const overflows = y + h > limit + 0.5;
    if (!overflows) continue;
    if (!splittable(el)) {
      if (el.tagName === 'TABLE' && !composing) {
        if (splitTable(el as HTMLTableElement)) continue;
        // hàng đầu không vừa chỗ còn lại của trang: cả bảng sang trang sau rồi xét lại để chia tiếp theo hàng
        if (!atTop) { pushWhole(); if (!retried.has(el)) { retried.add(el); i--; } }
        continue;
      }
      if (!atTop && (h <= usable(pg + 1) || y > pageTop + T(pg) + usable(pg) * 0.6)) pushWhole();
      continue;
    }
    // chia theo dòng: duyệt các dòng (đo một lần) với tọa độ ảo; sau mỗi khoảng trống các dòng sau dời theo shift
    const lines = linesOf(el, fr, z);
    if (!lines.length) { if (!atTop && h <= usable(pg + 1)) pushWhole(); continue; } // khối không có chữ (ảnh lớn)
    // giãn dòng bội số > 1 và chính xác: dòng chỉ ở lại khi đáy HỘP DÒNG của Word không quá lề dưới (CSS chia đều phần giãn hai
    // bên chữ: đáy hộp dòng = tâm chữ + nửa chiều cao dòng). Tối thiểu (phần giãn nằm trên chữ): theo đáy chữ như cũ.
    const lhx = el.dataset.lr === 'x' && /^(P|LI|H[1-6])$/.test(el.tagName) ? parseFloat(getComputedStyle(el).lineHeight) : NaN;
    // danh sách: mỗi mục là một đoạn riêng của Word – dòng mồ côi/góa xét trong từng mục (pid = mục chứa dòng), không theo cả khối
    const items = /^(UL|OL)$/.test(el.tagName) ? Array.from(el.querySelectorAll<HTMLElement>('li')).map((li) => ({ li, top: (li.getBoundingClientRect().top - fr.top) / z, h: li.getBoundingClientRect().height })).filter((x) => x.h > 0).sort((a, b) => a.top - b.top) : [];
    const pid = lines.map((L) => { let n = -1; for (let q = 0; q < items.length && items[q].top <= L.top + 2; q++) n = q; return n; });
    let elTop = y; // mép trên ảo của khối: chỉ dời khi đẩy cả khối (khoảng trống bên trong khối không dời mép trên)
    const pushBlock = () => { const before = shift; pushWhole(); elTop += shift - before; return shift !== before; };
    let guard2 = 0, j = 0;
    while (j < lines.length && guard2++ < lines.length * 3 + 50) { // khối dài (mục lục, đoạn nhiều trang) có thể hơn 200 dòng
      const L = lines[j];
      const vt = L.top + shift, vb0 = L.bottom + shift;
      // chính xác: hộp dòng cao đúng lhx (chân chữ ở 0,8 chiều cao dòng) – dòng ở lại khi ĐÁY HỘP DÒNG không quá lề dưới (đo trên PDF Word
      // tệp BCĐXCT trang 10: dòng còn vừa 0,3 px theo đáy nét chữ vẫn bị Word đẩy sang trang sau)
      const vb = !(lhx > 0 && L.bottom - L.top < lhx) ? vb0 : Math.max(vb0, (vt + vb0) / 2 + lhx / 2);
      const pgL = G.at(vt);
      const lim = G.top(pgL) + G.h(pgL) - B(pgL);
      // Word: dòng ở lại trang khi đáy nét chữ (đáy hộp dòng của Word – phần giãn dòng nằm phía trên chữ) không quá lề dưới
      if (!(vb > lim + 0.01 || vt > lim)) { j++; continue; }
      const k = j;
      const atTopNow = elTop <= G.top(pgL) + T(pgL) + 1;
      // đoạn chứa dòng k: [ps, pe]; tắt kiểm soát dòng mồ côi/góa (w:widowControl 0) thì cho 1 dòng ở lại / 1 dòng sang trang
      let ps = k, pe = k; while (ps > 0 && pid[ps - 1] === pid[k]) ps--; while (pe < lines.length - 1 && pid[pe + 1] === pid[k]) pe++;
      const wc = ((items[pid[k]]?.li ?? el).dataset.wc ?? el.dataset.wc) !== '0';
      let kk = k;
      if (wc && k - ps === 1) kk = ps; // 1 dòng mồ côi ở cuối trang: cả đoạn sang trang
      else if (wc && k - ps >= 2 && pe === k) kk = k - ps >= 3 ? k - 1 : ps; // 1 dòng góa ở đầu trang: kéo thêm một dòng; đoạn 2 + 1 → cả đoạn
      if (kk === 0) { // cả khối sang trang sau
        if (atTopNow) { if (k === 0) break; kk = k; } // đã ở đầu trang: không đẩy được, chia đúng chỗ vắt
        else { if (!pushBlock()) break; j = 0; continue; } // xét lại từ đầu với độ dời mới
      }
      if (!atTopNow && kk > 0 && h <= usable(pgL + 1) + 0.5 && ancAfterSplit(el, lines[kk])) { if (!pushBlock()) break; j = 0; continue; }
      if (!planSplit(el, lines, kk)) { if (!atTopNow) pushBlock(); break; }
      j = kk + 1;
    }
  }

  /* ---- pha 2: ghi DOM một lượt ---- */
  const tails = new Map<Node, { rest: Text; base: number }>(); // nút chữ đã bị tách: phần còn lại và vị trí gốc của nó
  for (const op of ops) {
    if (op.kind === 'gap') {
      const gap = document.createElement('span');
      gap.className = 'pg-gap';
      gap.contentEditable = 'false';
      gap.setAttribute('aria-hidden', 'true');
      gap.style.cssText = `float:left;width:100%;height:${op.height.toFixed(2)}px;clear:both;pointer-events:none`;
      const node = op.node;
      if (op.offset <= 0 || node.nodeType !== 3) node.parentNode?.insertBefore(gap, node);
      else {
        const t = tails.get(node); // nhiều khoảng trống trong cùng một nút chữ: tách tiếp trên phần còn lại
        const src = t ? t.rest : (node as Text);
        const off = Math.min(src.data.length, op.offset - (t ? t.base : 0));
        const rest = src.splitText(off);
        rest.parentNode?.insertBefore(gap, rest);
        tails.set(node, { rest, base: op.offset });
      }
      op.gap = gap;
    } else if (op.kind === 'push') {
      if (!op.el.dataset.push) { op.el.dataset.omt = op.el.style.marginTop; op.el.dataset.push = '1'; }
      op.el.style.marginTop = op.margin + 'px';
    } else if (op.kind === 'tbq') {
      if (!op.el.dataset.tbq) { op.el.dataset.otb = `${op.el.style.position}|${op.el.style.top}|${op.el.style.marginBottom}`; op.el.dataset.tbq = '1'; }
      op.el.style.position = 'relative'; op.el.style.top = -op.dy + 'px'; op.el.style.marginBottom = op.mb + 'px';
    } else if (op.kind === 'rpad') {
      const gap = document.createElement('span');
      gap.className = 'pg-gap';
      gap.contentEditable = 'false';
      gap.setAttribute('aria-hidden', 'true');
      gap.style.cssText = `float:left;width:100%;height:${op.height.toFixed(2)}px;clear:both;pointer-events:none`;
      if (op.first) op.cell.insertBefore(gap, op.cell.firstChild); else op.cell.appendChild(gap);
      op.gap = gap;
    } else if (op.kind === 'trgap') {
      // hàng trống (không ô) làm khoảng sang trang trong bảng: không vẽ viền ô, Tab/chọn ô không rơi vào
      const tr = document.createElement('tr');
      tr.className = 'pg-gap pg-gap-tr';
      tr.setAttribute('aria-hidden', 'true');
      tr.contentEditable = 'false';
      tr.style.height = op.height.toFixed(2) + 'px';
      op.row.parentNode?.insertBefore(tr, op.row);
      op.gap = tr;
    } else op.el.style.height = op.height + 'px';
  }

  /* ---- pha 3: đo lại một lượt, hiệu chỉnh sai số (cộng dồn theo thứ tự tài liệu) ----
     Đo lại mép trên vùng chữ: khi khoảng trống/đẩy trang thay đổi phía trên chỗ đang xem, trình duyệt tự cuộn bù (scroll anchoring)
     → tọa độ màn hình của cả tài liệu dời đi; dùng mốc cũ sẽ tưởng các khối chưa dời và đẩy thêm lần nữa (đoạn bị đẩy gấp đôi,
     bảng vắt qua mép trang, không thêm trang mới khi Enter/Ctrl+Enter ở cuối tài liệu). */
  fr = flow.getBoundingClientRect();
  const fixes: { op: PlanOp; d: number }[] = [];
  let cum = 0;
  const rr = rng(2);
  /** mép trên của dòng chữ đầu tiên sau khoảng trống (đo theo hình chữ, cùng hệ quy chiếu với linesOf): mọi khúc chữ trên cùng
   *  dòng đó – dòng có chữ to hơn ở giữa (vd. cỡ 16 trong đoạn cỡ 13) cao hơn ký tự đầu dòng, phải lấy mép trên cao nhất */
  const topAfter = (gap: HTMLElement): number | null => {
    // gốc duyệt là cả khối (khoảng trống có thể nằm trong <b>/<i>; phần còn lại của dòng ở ngoài thẻ đó)
    const w = document.createTreeWalker(gap.parentElement?.closest(BLOCK_OWNER) ?? gap.parentNode ?? gap, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    w.currentNode = gap;
    let top: number | null = null, bot = 0;
    const take = (rcs: DOMRect[]): boolean => {
      for (const rc of rcs) {
        const y = (rc.top - fr.top) / z, yb = (rc.bottom - fr.top) / z;
        if (top === null) { top = y; bot = yb; continue; }
        if (y < bot - 2) { top = Math.min(top, y); bot = Math.max(bot, yb); } else return true; // sang dòng sau
      }
      return false;
    };
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      if (n.nodeType === 3) {
        const t = n as Text; if (!t.data.trim() || t.parentElement?.closest('.wsh')) continue;
        rr.selectNodeContents(t);
        let rcs = Array.from(rr.getClientRects()).filter((x) => x.height >= 1);
        if (!rcs.length && t.parentElement) rcs = [t.parentElement.getBoundingClientRect()];
        if (take(rcs)) break;
        continue;
      }
      const e = n as HTMLElement;
      if (e.dataset.anc !== undefined && FLOAT_WRAP.test(e.dataset.wrap ?? '')) continue;
      if (e.classList.contains('pg-gap')) break; // khoảng trống chia trang kế tiếp: dòng này đã hết
      if (e.closest('.wsh')) continue;
      if (e.matches(INLINE_OBJ) && take([e.getBoundingClientRect()])) break;
    }
    return top;
  };
  // các ô của một hàng bị ngắt dời song song: hiệu chỉnh riêng từng ô (trừ phần đã hiệu chỉnh trước đó của chính ô đó),
  // hết hàng thì mọi thứ phía dưới dời theo ô dời nhiều nhất
  let gid = 0, gBase = 0, gMax = 0;
  const cellCum = new Map<Element, number>();
  // gMax: độ dời của ô dời nhiều nhất trong các ô bị ngắt (kể cả dời lên – trước đây chỉ tính dời xuống nên mỗi hàng ngắt
  // hụt dưới 1 px, dồn qua vài chục trang bảng thì chữ trang sau lấn lên lề trên)
  // hết hàng: phần dưới dời theo đáy mới của hàng = max(đáy chữ từng ô + độ dời của ô) − đáy cũ (ô dời mà không phải ô cao nhất
  // thì hàng không cao thêm – cộng thẳng độ dời của ô vào cum làm mọi trang sau lệch lên ~1 px mỗi lần)
  const cellBottom = (c: Element) => {
    const last = c.lastElementChild as HTMLElement | null;
    if (!last) return (c.getBoundingClientRect().top - fr.top) / z;
    return (last.getBoundingClientRect().bottom - fr.top) / z + (parseFloat(getComputedStyle(last).marginBottom) || 0);
  };
  let gRow: HTMLTableRowElement | null = null;
  const endGroup = () => {
    if (!gid) return;
    let sh = isFinite(gMax) ? gMax : 0;
    if (gRow) {
      let oldB = -Infinity, newB = -Infinity;
      for (const c of Array.from(gRow.cells)) { const b = cellBottom(c); oldB = Math.max(oldB, b); newB = Math.max(newB, b + (cellCum.get(c) ?? 0)); }
      if (isFinite(oldB)) sh = newB - oldB;
    }
    cum = gBase + sh; gid = 0; gRow = null; cellCum.clear();
  };
  for (const op of ops) {
    const g = op.kind === 'gap' || op.kind === 'push' ? op.grp : undefined;
    if ((g ?? 0) !== gid) { endGroup(); if (g) { gid = g; gBase = cum; gMax = -Infinity; } }
    let d = 0;
    if (op.kind === 'gap') { if (!op.gap) continue; const t = topAfter(op.gap); if (t === null) continue; d = op.target - t; }
    else if (op.kind === 'push') d = op.target - Y0(op.el);
    else if (op.kind === 'trgap') { if (!op.gap) continue; d = op.target - Y0(op.row); }
    else if (op.kind === 'rpad' || op.kind === 'tbq') continue;
    else if (op.next) d = op.goal - Y0(op.next);
    if (g && (op.kind === 'gap' || op.kind === 'push') && op.cell) {
      if (!gRow) gRow = op.cell.closest('tr');
      const cc = cellCum.get(op.cell) ?? 0;
      d -= gBase + cc;
      if (Math.abs(d) > 0.5) { fixes.push({ op, d }); cellCum.set(op.cell, cc + d); gMax = Math.max(gMax, cc + d); }
      else gMax = Math.max(gMax, cc);
      continue;
    }
    d -= cum;
    if (Math.abs(d) > 0.5) { fixes.push({ op, d }); cum += d; }
  }
  endGroup();
  for (const { op, d } of fixes) {
    if (op.kind === 'gap' && op.gap) op.gap.style.height = Math.max(0, parseFloat(op.gap.style.height) + d).toFixed(2) + 'px';
    else if (op.kind === 'push') op.el.style.marginTop = parseFloat(op.el.style.marginTop) + d + 'px';
    else if (op.kind === 'brk') op.el.style.height = Math.max(0, parseFloat(op.el.style.height) + d) + 'px';
    else if (op.kind === 'trgap' && op.gap) op.gap.style.height = Math.max(0, parseFloat(op.gap.style.height) + d).toFixed(2) + 'px';
  }
  if (fixes.length) fr = flow.getBoundingClientRect(); // cuộn bù sau khi hiệu chỉnh (như trên)
  { // ghi lại các khối bắt đầu trang (lề đẩy/sau dấu ngắt) → lần chia trang từng phần sau biết điểm hội tụ
    // hội tụ: trang đầu các section phía sau giữ như lần trước, dời đúng số trang chênh lệch
    const cvs = conv as { i: number; d: number; dy: number } | null;
    if (cvs) { const top = starts.length ? starts[starts.length - 1].sec : 0; starts = starts.concat(oldStarts.filter((x) => x.sec > top).map((x) => ({ pg: x.pg + cvs.d, sec: x.sec }))); G = pageGeo(o, starts); }
    const start = new Map<HTMLElement, number>();
    blocks.forEach((b, i) => {
      if (!b.isConnected || !startsPage(b, blocks[i - 1])) return;
      const y = Y0(b), k = G.at(y);
      const off = y - (G.top(k) + T(k));
      if (Math.abs(off) < 1.5 || (b.dataset.pbb === '1' && off > 0 && off < 80)) start.set(b, k); // đoạn "ngắt trang trước": cách đầu trang một khoảng trước đoạn
    });
    const lb = blocks[blocks.length - 1];
    LAST.set(ed, { start, n: Math.max(1, G.at(Math.max(0, (lb ? Y0(lb) + Hh(lb) : 0) - 1)) + 1), starts });
  }
  let keep: HTMLElement | null = null;
  if (incr && ovl0) {
    // lớp phủ cũ: bảng phía trên đoạn chia lại giữ nguyên, bảng trong đoạn dựng lại, bảng phía sau dời theo số trang chênh lệch
    const cv = conv as { i: number; d: number; dy: number } | null;
    const idx = new Map(blocks.map((b, k) => [b, k]));
    const blockOf = (t: Element | undefined) => { let e: Element | null | undefined = t; while (e && e.parentElement !== ed) e = e.parentElement; return e ? idx.get(e as HTMLElement) ?? -1 : -1; };
    for (const c of Array.from(ovl0.children) as OvlEl[]) {
      const k = blockOf(c.__t);
      if (k < 0 || !c.__t?.isConnected) { c.remove(); continue; }
      if (k < i0) continue;
      if (cv && k > cv.i) { if (cv.dy) c.style.top = parseFloat(c.style.top) + cv.dy + 'px'; continue; }
      c.remove();
    }
    keep = ovl0;
    fr = flow.getBoundingClientRect();
  }
  if (reps.length || bands.length || keep) tableOverlay(flow, ed, fr, z, G, B, T, ops, bands, reps, keep);
  const last = blocks[blocks.length - 1];
  const end = last ? Y0(last) + Hh(last) : 0;
  restoreSel(ed, sel);
  const dbgW = window as unknown as { __pgRuns?: unknown[] };
  if (dbgW.__pgRuns) dbgW.__pgRuns.push({ incr, i0, fi, fiMax, conv, n: blocks.length });
  if ((window as unknown as { __pgDebug?: boolean }).__pgDebug) (window as unknown as { __pgLast?: unknown }).__pgLast = { vTop, ops: ops.map((op) => ({ ...op, node: undefined, el: op.kind === 'gap' ? undefined : op.kind === 'trgap' ? 'TR' : op.kind === 'rpad' ? 'TD' : op.el.tagName, text: op.kind === 'gap' ? (op.node.textContent ?? '').slice(op.offset, op.offset + 20) : '' })), fixes: fixes.map((f) => ({ kind: f.op.kind, d: f.d })) };
  return Math.max(1, G.at(Math.max(0, end - 1)) + 1);
}

/** Tọa độ đáy các dòng chữ (đánh số dòng; all = mọi khối lá kể cả trong bảng, đoạn trống – để kẻ lưới theo dòng) */
const LEAF_SEL = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, .toc-row, td, th';
export function lineTops(flow: HTMLElement, ed: HTMLElement, all = false): number[] {
  const fr = flow.getBoundingClientRect();
  const z = fr.height / (flow.offsetHeight || 1) || 1;
  const out: number[] = [];
  const blocks = all
    ? Array.from(ed.querySelectorAll<HTMLElement>(LEAF_SEL)).filter((b) => !b.querySelector(LEAF_SEL) && !b.closest('.obj-layer, .pg-gap, .footnotes, .wsh'))
    : ed.querySelectorAll(':scope > p, :scope > h1, :scope > h2, :scope > h3, :scope > ul > li, :scope > ol > li, :scope > .cols > p');
  const r = rng(3);
  blocks.forEach((b) => {
    r.selectNodeContents(b);
    const rects = Array.from(r.getClientRects()).filter((rc) => rc.height >= 2).sort((a, c) => a.top - c.top);
    if (all && !rects.length) {
      // đoạn trống (<p><br></p>): một dòng = hộp nội dung của đoạn
      const br = (b as HTMLElement).getBoundingClientRect();
      if (br.height >= 2) out.push((br.bottom - fr.top) / z);
      return;
    }
    let top = -1e9, bottom = -1e9;
    rects.forEach((rc) => {
      if (rc.top < bottom - 3) { bottom = Math.max(bottom, rc.bottom); return; }
      if (bottom > -1e9) out.push((bottom - fr.top) / z);
      top = rc.top; bottom = rc.bottom;
    });
    if (bottom > -1e9) out.push((bottom - fr.top) / z);
    void top;
  });
  out.sort((a, b) => a - b);
  return all ? out.filter((y, i) => i === 0 || y - out[i - 1] > 1.5) : out;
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
/** Chèn dấu ngắt tại con trỏ; trả về phần tử dấu ngắt (false nếu không chèn được) */
export function insertBreak(ed: HTMLElement, kind: string): HTMLElement | false {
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
    return brk;
  }
  // con trỏ ở đầu đoạn (trước nó không có chữ/ảnh): dấu ngắt đứng trước đoạn, đoạn sang trang sau nguyên vẹn –
  // không để lại đoạn trống thừa (như Word: Ctrl+Enter đầu đoạn = một đoạn chứa ngắt trang + đoạn cũ)
  if (kind === 'page' || kind === 'col') {
    const pre = document.createRange(); pre.setStart(block, 0); pre.setEnd(r.startContainer, r.startOffset);
    const f = pre.cloneContents();
    if (!(f.textContent ?? '').replace(/\u200B/g, '').trim() && !f.querySelector('img, table, .kobj, .eq, .tabst')) {
      container.insertBefore(brk, block);
      placeCaret(block);
      return brk;
    }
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
  return brk;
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

/* Lớp phủ khi bảng chạy qua trang (pha 4, sau khi đã đo lại): hàng tiêu đề lặp lại ở đầu trang và "mặt nạ" che đường viền
   dọc của hàng bị ngắt chỗ lề dưới – khe giữa hai trang – lề trên, vẽ viền dưới phần hàng ở trang trước và viền trên phần hàng
   ở trang sau như Word. Nằm trong .body-flow ngoài .ed (không sửa, không lưu, không lẫn vào chữ/tìm kiếm/hoàn tác của tài liệu). */
function tableOverlay(flow: HTMLElement, ed: HTMLElement, fr: DOMRect, z: number, G: PageGeo, B: (pg: number) => number, T: (pg: number) => number,
  ops: PlanOp[], bands: { grp: number; table: HTMLTableElement; row: HTMLTableRowElement; pg: number; hdr: boolean }[], reps: { table: HTMLTableElement; hdr: HTMLTableRowElement[]; pg: number }[], keep?: HTMLElement | null) {
  const edR = fr; // lớp phủ đặt trong .body-flow: tọa độ theo khung .body-flow
  const eTop = 0;
  const ovl = keep ?? document.createElement('div');
  if (!keep) {
    ovl.className = 'ed pg-ovl'; // ngoài vùng soạn thảo (không lẫn vào chữ, bảng của tài liệu), vẫn nhận kiểu bảng .ed td
    ovl.contentEditable = 'false';
    ovl.setAttribute('aria-hidden', 'true');
    ovl.style.cssText = 'position:absolute;left:0;top:0;width:100%;height:0;min-height:0;pointer-events:none;z-index:1';
  }
  const add: HTMLElement[] = []; // gắn một lần sau khi đo xong (lớp phủ đang gắn: mỗi lần thêm rồi đo = dựng lại bố cục)
  const sheet = flow.parentElement?.querySelector<HTMLElement>('.sheet');
  const pageBg = sheet ? getComputedStyle(sheet).backgroundColor : '#ffffff';
  let gapBg = '#e5e7eb';
  for (let e = flow.parentElement; e; e = e.parentElement) { const c = getComputedStyle(e).backgroundColor; if (c && !/^(transparent|rgba\(0, 0, 0, 0\))$/.test(c)) { gapBg = c; break; } }
  const line = (w: string, st: string, c: string) => (parseFloat(w) > 0 && st !== 'none' && st !== 'hidden' ? `${w} ${st} ${c}` : 'none');
  for (const b of bands) {
    let y1 = -Infinity;
    for (const op of ops) {
      if ((op.kind !== 'gap' && op.kind !== 'push') || op.grp !== b.grp || op.pg !== b.pg) continue;
      const y = op.kind === 'gap' ? (op.gap ? (op.gap.getBoundingClientRect().top - fr.top) / z : -Infinity)
        : (op.el.getBoundingClientRect().top - fr.top) / z - (parseFloat(op.el.style.marginTop) || 0) + (op.m0 ?? 0);
      y1 = Math.max(y1, y);
    }
    const limit = G.top(b.pg) + G.h(b.pg) - B(b.pg);
    if (!isFinite(y1)) y1 = limit;
    y1 = Math.min(y1, limit);
    const y2 = G.top(b.pg + 1) + T(b.pg + 1);
    if (y2 - y1 < 1) continue;
    const tr = b.table.getBoundingClientRect();
    const c0 = b.row.cells[0]; const cs = c0 ? getComputedStyle(c0) : null;
    const m = document.createElement('div');
    const a1 = G.top(b.pg) + G.h(b.pg) - y1, a2 = G.top(b.pg + 1) - y1;
    m.className = 'pg-mask';
    (m as OvlEl).__t = b.table;
    m.style.cssText = `position:absolute;box-sizing:border-box;left:${(tr.left - edR.left) / z - 1}px;width:${tr.width / z + 2}px;top:${y1 - eTop}px;height:${y2 - y1}px;`
      + `background:linear-gradient(to bottom, ${pageBg} 0px, ${pageBg} ${a1}px, ${gapBg} ${a1}px, ${gapBg} ${a2}px, ${pageBg} ${a2}px);`
      + (cs ? `border-top:${line(cs.borderBottomWidth, cs.borderBottomStyle, cs.borderBottomColor)};${b.hdr ? '' : `border-bottom:${line(cs.borderTopWidth, cs.borderTopStyle, cs.borderTopColor)};`}` : '');
    add.push(m);
  }
  const done = new Set<string>();
  for (const r of reps) {
    const key = r.pg + '|' + Array.prototype.indexOf.call(ed.querySelectorAll('table'), r.table);
    if (done.has(key) || !r.hdr.length) continue;
    done.add(key);
    const y = G.top(r.pg) + T(r.pg);
    const tb = r.table.cloneNode(false) as HTMLTableElement;
    tb.removeAttribute('id');
    if (tb.dataset.sx !== undefined) unSx(tb); // dời theo trang ngang (lề !important) không áp cho bản sao đặt tuyệt đối
    const body = document.createElement('tbody');
    for (const row of r.hdr) {
      const c = row.cloneNode(true) as HTMLTableRowElement;
      c.querySelectorAll('.pg-gap').forEach((x) => x.remove());
      c.querySelectorAll('[id]').forEach((x) => x.removeAttribute('id'));
      Array.from(c.cells).forEach((cell, i) => {
        const rc = row.cells[i]?.getBoundingClientRect();
        if (rc) { cell.style.width = rc.width / z + 'px'; cell.style.height = rc.height / z + 'px'; cell.style.boxSizing = 'border-box'; }
      });
      body.appendChild(c);
    }
    tb.appendChild(body);
    const tr = r.table.getBoundingClientRect();
    tb.style.position = 'absolute'; tb.style.left = (tr.left - edR.left) / z + 'px'; tb.style.top = y - eTop + 'px';
    tb.style.width = tr.width / z + 'px'; tb.style.margin = '0'; tb.style.tableLayout = 'fixed'; tb.style.background = pageBg;
    tb.classList.add('pg-hdr');
    (tb as unknown as OvlEl).__t = r.table;
    add.push(tb);
  }
  if (add.length) ovl.append(...add);
  if (ovl.childNodes.length && !ovl.parentNode) flow.appendChild(ovl);
  else if (!ovl.childNodes.length) ovl.remove();
}
/** phần tử lớp phủ bảng (mặt nạ chỗ ngắt, hàng tiêu đề lặp) nhớ bảng của nó – chia trang từng phần giữ/dời/dựng lại theo bảng */
type OvlEl = HTMLElement & { __t?: HTMLTableElement };
