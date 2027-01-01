/* =====================================================================
   Bố cục trang của Writer: khổ giấy, lề, phân trang theo khối,
   ngắt trang/section, số trang, số dòng, đổi kiểu chữ
   ===================================================================== */

import { t } from '../../i18n/core';
import { rowLenPt } from './docx-common';
import { markBoxes } from './para-box';
import { clearShadeCut } from './shade-cut';
import { DEFAULT_LHF, fontLineFactor, fontVMetrics, vmetricVars, fontTouched, LH_OWN } from './lineh';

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
  rawCols?: boolean; // section cuối có nhiều cột nhưng không dựng được khung .cols: khi lưu giữ w:cols gốc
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
  pnLast?: { restart: boolean; start: number; fmt: '1' | 'i' | 'I' | 'a' | 'A'; chap?: { l: number; s: string } };
  /** số trang section đầu kèm số chương */ pnChap?: { l: number; s: string };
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
  // tệp Word ghi A4 bằng 11.905–11.909 twip (210–210,06 mm): giữ đúng số trong tệp, lệch 0,1 px là đổi chỗ xuống dòng ở dòng vừa khít
  const std = PAPERS[s.paper] ?? PAPERS.A4, near = s.custom && Math.abs(s.custom[0] - std[0]) < 1.5 && Math.abs(s.custom[1] - std[1]) < 1.5;
  const [w, h] = s.paper === 'Tùy chỉnh' || near ? s.custom : std;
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
  /** Normal của tệp tắt kiểm soát dòng mồ côi/góa: đoạn gõ thêm (chưa có XML gốc) cũng tắt như khi mở lại tệp */
  wcOff?: boolean;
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
  /** tỉ lệ thu phóng giao diện đang đặt cho tài liệu (1 = 100%) – xem exactZoom */
  zoom?: number;
  /** Chú thích cuối trang đặt ở chân trang như Word: h = chiều cao (px) chú thích của số tham chiếu ref khi dàn theo bề rộng vùng
   *  chữ của section sec; sep = chiều cao vạch ngăn. Dòng chứa số tham chiếu chỉ ở lại trang khi còn đủ chỗ cho cả chú thích của nó. */
  fn?: { h: (ref: HTMLElement, sec: number) => number; sep: number };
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
export const isComposing = () => composing;
/** cụm bộ gõ đang nằm trong el. Bàn phím Android để mọi từ ở trạng thái này tới dấu cách (thu nhỏ cửa sổ thì kéo dài mãi): chỉ đoạn, hàng
    đang gõ phải giữ nguyên nút chữ, phần còn lại của tài liệu vẫn chia trang như thường (trước đây mọi bảng thôi ngắt, chạy liền qua khe trang) */
const composingIn = (el: Node | null | undefined) => { if (!composing || !el) return false; const f = window.getSelection()?.focusNode; return !!f && el.contains(f); };
/** chỗ đang gõ đã có khoảng ngắt trang bên trong (đoạn, hàng bảng vắt qua hai trang): chia lại sẽ cắt ngang cụm đang gõ → chờ gõ xong */
export const composingSplit = (ed: HTMLElement): boolean => {
  const f = composing ? window.getSelection()?.focusNode : null; if (!f || !ed.contains(f)) return false;
  let u = (f.nodeType === 1 ? f as Element : f.parentElement)!.closest('p, li, h1, h2, h3, h4, h5, h6');
  for (let r = u?.closest('tr') ?? null; r && ed.contains(r); r = r.parentElement?.closest('tr') ?? null) u = r;
  return !!u && ed.contains(u) && !!u.querySelector('.pg-gap, [data-push]');
};

/** trả lại vị trí/lề dưới của ảnh "Trên và dưới" đã kéo lên khi chia trang (op tbq) */
function untbq(b: HTMLElement) {
  const o = (b.dataset.otb ?? '||').split('|');
  b.style.position = o[0]; b.style.top = o[1]; b.style.marginBottom = o[2];
  delete b.dataset.tbq; delete b.dataset.otb;
}
/** Gỡ phần dàn lề đối xứng trong các đoạn vắt qua trang chẵn/lẻ (mirrorBlocks): khối giữ chỗ .pg-mir và bề rộng nới thêm */
export function clearMirror(root: ParentNode) {
  const fix = (b: HTMLElement) => { b.style.width = ''; b.style.removeProperty('--mird'); b.style.removeProperty('--mirm'); if (b.style.minWidth.startsWith('calc(')) b.style.minWidth = ''; delete b.dataset.mirw; };
  if ((root as HTMLElement).dataset?.mirw !== undefined) fix(root as HTMLElement);
  root.querySelectorAll<HTMLElement>('[data-mirw]').forEach(fix);
  root.querySelectorAll('.pg-mir').forEach((x) => x.remove());
}
const MIR_LEAF = 'p, li, h1, h2, h3, h4, h5, h6, .toc-row';
/** Lề đối xứng (trang chẵn đổi lề trái ↔ phải): dời ngang từng khối theo trang chứa nó. shift(k) = độ dời (px) của trang k,
 *  pageAt(y) = trang chứa tọa độ y (px tính từ đỉnh ed, chưa thu phóng).
 *  – khối nằm gọn một trang: translate;
 *  – bảng, danh sách, mục lục vắt qua nhiều trang: dời từng hàng/mục/dòng theo trang của nó;
 *  – ĐOẠN vắt qua hai trang: các dòng phải lệch nhau trong cùng một khối → nới khối rộng thêm |dx| rồi đặt khối float giữ chỗ
 *    (.pg-gap.pg-mir, không phải nội dung) bên phải phần nằm ở trang lệch trái và bên trái phần ở trang lệch phải: mỗi dòng vẫn
 *    rộng đúng như cũ (ngắt dòng không đổi), chỉ đổi vị trí ngang. */
export function mirrorBlocks(ed: HTMLElement, on: boolean, shift: (k: number) => number, pageAt: (y: number) => number) {
  if (!on) {
    if (ed.querySelector('[data-mirw], .pg-mir')) clearMirror(ed);
    mirrorBorders(ed, [], shift, pageAt);
    for (const el of Array.from(ed.querySelectorAll<HTMLElement>('[style*="translate"]'))) if (el.style.translate) el.style.translate = '';
    return;
  }
  const z = zoomOf(ed), top0 = ed.getBoundingClientRect().top;
  const yOf = (v: number) => (v - top0) / z;
  // mọi thao tác ghi (độ dời, gỡ/đặt khối giữ chỗ) gom lại, làm sau khi đã đo hết: ghi rồi đo xen kẽ thì mỗi hàng bắt trình duyệt dàn lại cả
  // bảng dài (Tập 4: bảng vài trăm hàng, riêng bước này mất hơn 40 giây). Độ dời ngang không đổi tọa độ dọc nên đo trước vẫn đúng.
  const writes: (() => void)[] = [];
  const setT = (el: HTMLElement, v: number) => { const t = Math.abs(v) < 0.01 ? '' : `${v}px 0`; if (el.style.translate !== t) writes.push(() => { el.style.translate = t; }); };
  const noT = (root: HTMLElement) => writes.push(() => root.querySelectorAll<HTMLElement>('[style*="translate"]').forEach((x) => { if (x.style.translate) x.style.translate = ''; }));
  const unsplit = (el: HTMLElement) => { if (el.dataset.mirw !== undefined || el.querySelector('.pg-mir')) writes.push(() => clearMirror(el)); };
  const minW: { el: HTMLElement; d: number }[] = []; // đoạn trong ô của bảng tự co giãn cột: giữ nguyên bề rộng tối thiểu của cột
  const mixT: HTMLTableElement[] = []; // bảng có hàng dời khác nhau: đường kẻ vẽ lại ở mirrorBorders
  /** đoạn lá: các phần ngăn bởi khoảng chia trang trong đoạn */
  const leaf = (el: HTMLElement, inh: number, r: DOMRect) => {
    const gaps = Array.from(el.querySelectorAll<HTMLElement>('.pg-gap')).filter((g) => !g.classList.contains('pg-mir') && g.tagName === 'SPAN' && g.closest(MIR_LEAF) === el);
    const a0 = shift(pageAt(yOf(r.top) + 1));
    const cs = gaps.length ? getComputedStyle(el) : null;
    const plain = !!cs && !(parseFloat(cs.borderLeftWidth) || parseFloat(cs.borderRightWidth) || parseFloat(cs.borderTopWidth) || parseFloat(cs.borderBottomWidth)) && /rgba\(0, 0, 0, 0\)|transparent/.test(cs.backgroundColor);
    const cell = plain ? el.closest<HTMLElement>('td, th') : null;
    const gr = plain ? gaps.map((g) => g.getBoundingClientRect()) : [];
    const sh = [a0, ...gr.map((q) => shift(pageAt(yOf(q.bottom) + 1)))];
    const lo = Math.min(...sh), hi = Math.max(...sh);
    if (!plain || hi - lo < 0.01) { unsplit(el); setT(el, a0 - inh); return; }
    const d = hi - lo, pt = parseFloat(cs!.paddingTop) || 0, pb = parseFloat(cs!.paddingBottom) || 0;
    // chiều cao từng phần (px chưa thu phóng): đỉnh vùng chữ → khoảng 1, sau khoảng i → khoảng i+1, … → đáy vùng chữ
    const hs = sh.map((_v, i) => ((i < gr.length ? gr[i].top : r.bottom - pb * z) - (i ? gr[i - 1].bottom : r.top + pt * z)) / z);
    const sig = `${d.toFixed(2)}|${sh.map((v, i) => `${v > lo ? 'l' : 'r'}${hs[i].toFixed(1)}`).join(',')}${cell ? '|' + cell.clientWidth : ''}`;
    setT(el, lo - inh);
    if (el.dataset.mirw === sig && el.querySelectorAll('.pg-mir').length === sh.length) return;
    const w0 = el.dataset.mirw !== undefined ? parseFloat(cs!.width) - parseFloat(el.dataset.mirw) : parseFloat(cs!.width);
    const auto = !!cell && getComputedStyle(cell.closest('table')!).tableLayout !== 'fixed';
    const mrg = !cell ? '' : el.dataset.mirw !== undefined ? el.style.getPropertyValue('--mirm') : cs!.marginRight;
    // ghi sau khi đo xong mọi khối: ghi rồi đo xen kẽ thì mỗi hàng vắt qua trang bắt trình duyệt dựng lại cả bảng dài
    writes.push(() => {
      clearMirror(el);
      if (parseFloat(mrg)) el.style.setProperty('--mirm', mrg); // trong ô: lề phải âm bù phần nới (styles.css), không thì bảng tự co giãn cột theo
      // trong ô không ghi bề rộng: bảng tự co giãn cột (layout auto) lấy bề rộng ghi cứng làm bề rộng tối thiểu của cột
      if (!cell) el.style.width = (w0 + d).toFixed(3) + 'px';
      else if (auto) minW.push({ el, d });
      el.dataset.mirw = sig;
      // ảnh nội dòng rộng bằng vùng chữ (max-width:100%) phải tính theo bề rộng thật của đoạn, không theo bề rộng đã nới: nếu không ảnh
      // không vừa cạnh khối giữ chỗ và rơi xuống dưới nó – sang hẳn trang sau nữa (Tập 7: hình 1 để trống cả trang 6)
      el.style.setProperty('--mird', d.toFixed(3) + 'px');
      sh.forEach((v, i) => {
        const f = document.createElement('span');
        f.className = 'pg-gap pg-mir'; f.contentEditable = 'false'; f.setAttribute('aria-hidden', 'true');
        f.style.cssText = `float:${v > lo ? 'left' : 'right'};width:${d.toFixed(3)}px;height:${Math.max(0, hs[i] - 0.5).toFixed(2)}px;${i ? 'clear:both;' : ''}pointer-events:none`;
        if (i) gaps[i - 1].after(f); else el.insertBefore(f, el.firstChild);
      });
    });
  };
  const place = (el: HTMLElement, inh: number) => {
    if (el.classList.contains('pg-gap') || el.classList.contains('obj-layer')) return;
    const r = el.getBoundingClientRect();
    const k0 = pageAt(yOf(r.top) + 1), k1 = r.height > 2 ? pageAt(yOf(r.bottom) - 1) : k0;
    let mixed = false; for (let k = k0 + 1; k <= k1 && !mixed; k++) if (shift(k) !== shift(k0)) mixed = true;
    const s0 = shift(k0);
    if (el instanceof HTMLTableElement) {
      // bảng dài qua nhiều trang: dời từng hàng theo trang của hàng đó (trang chẵn/lẻ xen nhau trong cùng một bảng)
      setT(el, mixed ? -inh : s0 - inh);
      if (mixed) mixT.push(el);
      for (const row of Array.from(el.rows)) {
        if (row.classList.contains('pg-gap')) continue;
        const q = mixed ? row.getBoundingClientRect() : null;
        const a = q ? shift(pageAt(yOf(q.top) + 1)) : 0;
        // hàng cao vắt qua trang: chữ ở phần sang trang dời theo trang của phần đó
        let span = false; if (q && q.height > 2) { const p0 = pageAt(yOf(q.top) + 1), p1 = pageAt(yOf(q.bottom) - 1); for (let k = p0 + 1; k <= p1 && !span; k++) span = shift(k) !== a; }
        setT(row, a);
        // ô gộp dọc bắt đầu ở hàng này kéo sang trang sau: hàng nằm gọn một trang nhưng ô thì vắt trang, chữ ở phần sau dời theo trang đó
        const tall = !span && q ? Array.from(row.cells).filter((c) => { if (c.rowSpan < 2) return false; const v = c.getBoundingClientRect(), p1 = pageAt(yOf(v.bottom) - 1); for (let k = pageAt(yOf(q.top) + 1) + 1; k <= p1; k++) if (shift(k) !== a) return true; return false; }) : [];
        if (tall.length) {
          row.dataset.mirk = '1';
          for (const c of Array.from(row.cells)) {
            const on = tall.includes(c);
            for (const b of Array.from(c.children)) if (b.matches('p, h1, h2, h3, h4, h5, h6, ul, ol, table, blockquote, div:not(.pg-gap)')) { if (on) place(b as HTMLElement, a); else { unsplit(b as HTMLElement); setT(b as HTMLElement, 0); noT(b as HTMLElement); } }
          }
        } else if (span) { row.dataset.mirk = '1'; for (const c of Array.from(row.cells)) for (const b of Array.from(c.children)) if (b.matches('p, h1, h2, h3, h4, h5, h6, ul, ol, table, blockquote, div:not(.pg-gap)')) place(b as HTMLElement, a); }
        else if (row.dataset.mirk !== undefined) { delete row.dataset.mirk; noT(row); if (row.querySelector('[data-mirw], .pg-mir')) writes.push(() => clearMirror(row)); }
      }
      return;
    }
    if (!mixed) { if (el.dataset.mirk !== undefined) { delete el.dataset.mirk; noT(el); } unsplit(el); setT(el, s0 - inh); return; }
    const kids = Array.from(el.children).filter((c) => c.matches('ul, ol, li, p, h1, h2, h3, h4, h5, h6, .toc-row, .toc-h, table, blockquote, div:not(.pg-gap)')) as HTMLElement[];
    if (el.matches(MIR_LEAF) && !kids.length) { leaf(el, inh, r); return; }
    if (!kids.length) { setT(el, s0 - inh); return; }
    // khối chứa (danh sách, mục lục, mục có danh sách con): chữ của chính nó theo trang đầu, khối con dời riêng
    el.dataset.mirk = '1';
    const own = el.matches('li') ? s0 : inh;
    setT(el, own - inh);
    for (const c of kids) place(c, own);
  };
  for (const c of Array.from(ed.children)) place(c as HTMLElement, 0);
  writes.forEach((f) => f());
  // Lề phải âm (phần nới) làm bề rộng tối thiểu của cột hụt đúng bằng phần nới: bảng tự co giãn chia lại cột, chữ dài/ngắn đi sau khi đã
  // chia trang (bảng nhiều cột hẹp trên giấy A5). Bù bằng min-width = từ dài nhất + phần nới; đo gộp một lần.
  if (minW.length) {
    minW.forEach(({ el }) => { el.style.minWidth = ''; el.style.width = 'min-content'; });
    const m = minW.map(({ el }) => el.getBoundingClientRect().width / z);
    minW.forEach(({ el, d }, i) => { el.style.width = ''; el.style.minWidth = `calc(0px + ${(m[i] + d).toFixed(3)}px)`; });
  }
  mirrorBorders(ed, mixT, shift, pageAt);
}
type Edge = { w: number; st: string; c: string } | null;
const edgeCache = new WeakMap<HTMLElement, { k: string; e: Edge[] }>();
/** Đường kẻ của bảng viền gộp do trình duyệt vẽ theo CẢ BẢNG, không dời theo từng hàng: chữ ở trang chẵn (lề đối xứng) dời sang một bên
 *  còn đường kẻ đứng yên. Ở các hàng được dời (và hàng vắt qua hai trang lệch nhau) viền thật để trong suốt (tr[data-mb]), vẽ lại
 *  bằng svg.pg-mbd nằm ngoài vùng soạn thảo, đúng độ dời của từng trang; hàng tiêu đề lặp lại ở lớp phủ dời theo trang của nó. */
function mirrorBorders(ed: HTMLElement, tables: HTMLTableElement[], shift: (k: number) => number, pageAt: (y: number) => number) {
  const flow = ed.parentElement; if (!flow) return;
  let svg = flow.querySelector<SVGSVGElement>(':scope > svg.pg-mbd');
  const ovl = flow.querySelector<HTMLElement>(':scope > .pg-ovl');
  const tset = new Set(tables.filter((t) => getComputedStyle(t).borderCollapse === 'collapse'));
  ed.querySelectorAll<HTMLElement>('tr[data-mb]').forEach((x) => { if (!tset.has(x.closest('table')!)) delete x.dataset.mb; });
  const own = (ovl ? Array.from(ovl.children) : []) as OvlEl[];
  const z = zoomOf(ed), eTop = ed.getBoundingClientRect().top, fr = flow.getBoundingClientRect();
  const Y = (v: number) => (v - eTop) / z, dY = (eTop - fr.top) / z, X = (v: number) => (v - fr.left) / z;
  for (const o of own) {
    if (o.classList.contains('pg-mask')) { const on = !!o.__t && tset.has(o.__t as HTMLTableElement); if (on) o.dataset.mb = '1'; else { delete o.dataset.mb; o.classList.remove('clear'); } continue; }
    const v = o.__t && tables.includes(o.__t as HTMLTableElement) ? shift(pageAt((parseFloat(o.style.top) || 0) - dY + 1)) : 0;
    const t = Math.abs(v) < 0.01 ? '' : `${v}px 0`; if (o.style.translate !== t) o.style.translate = t;
  }
  if (!tset.size) { svg?.remove(); return; }
  /* chọn hàng cần vẽ lại, đọc viền (viền thật đang trong suốt thì gỡ dấu trước khi đọc, đọc gộp một lần) */
  type Row = { row: HTMLTableRowElement; r: DOMRect; s: number; gap: boolean };
  const todo: { t: HTMLTableElement; rows: Row[]; masks: OvlEl[] }[] = [];
  const miss: HTMLElement[] = [], offRows = new Set<HTMLElement>();
  const keyOf = (c: HTMLElement, t: HTMLElement) => `${c.style.cssText}|${c.className}|${(c.parentElement as HTMLTableRowElement).rowIndex}|${t.className}|${t.dataset.ts ?? ''}`;
  for (const t of tset) {
    const rows: Row[] = [];
    for (const row of Array.from(t.rows)) {
      const r = row.getBoundingClientRect(); if (!r.height) continue;
      const gap = row.classList.contains('pg-gap');
      // ô gộp dọc bắt đầu ở hàng này có thể kéo sang trang sau, đường kẻ của nó cũng phải vẽ lại theo từng trang
      let bot = r.bottom; for (const c of Array.from(row.cells)) if (c.rowSpan > 1) bot = Math.max(bot, c.getBoundingClientRect().bottom);
      const a = pageAt(Y(r.top) + (gap ? -1 : 1)), b = pageAt(Y(bot) + (gap ? 1 : -1));
      let any = false; for (let k = a; k <= b && !any; k++) any = Math.abs(shift(k)) > 0.01;
      if (!any) { if (row.dataset.mb !== undefined) offRows.add(row); continue; }
      rows.push({ row, r, s: gap ? 0 : shift(a), gap });
      for (const c of Array.from(row.cells)) if (edgeCache.get(c)?.k !== keyOf(c, t)) { miss.push(c); if (row.dataset.mb !== undefined) offRows.add(row); }
    }
    todo.push({ t, rows, masks: own.filter((o) => o.__t === t && o.classList.contains('pg-mask')) });
  }
  offRows.forEach((x) => delete x.dataset.mb);
  const edge = (w: string, st: string, c: string): Edge => (parseFloat(w) > 0 && st !== 'none' && st !== 'hidden' && !/^(transparent|rgba\(\d+, \d+, \d+, 0\))$/.test(c) ? { w: parseFloat(w), st, c } : null);
  for (const c of miss) {
    const cs = getComputedStyle(c), t = c.closest('table')!;
    edgeCache.set(c, { k: keyOf(c, t), e: [edge(cs.borderTopWidth, cs.borderTopStyle, cs.borderTopColor), edge(cs.borderRightWidth, cs.borderRightStyle, cs.borderRightColor), edge(cs.borderBottomWidth, cs.borderBottomStyle, cs.borderBottomColor), edge(cs.borderLeftWidth, cs.borderLeftStyle, cs.borderLeftColor)] });
  }
  /* gom đoạn thẳng theo kiểu nét; hai đoạn nối tiếp nhau trên cùng đường thì ghép */
  const seg = new Map<string, Map<string, [number, number][]>>();
  const put = (e: Edge, v: boolean, at: number, a: number, b: number) => {
    if (!e || b - a < 0.05) return;
    const k = `${Math.max(e.w, 1 / z).toFixed(3)}|${e.st}|${e.c}`, m = seg.get(k) ?? new Map<string, [number, number][]>();
    seg.set(k, m);
    const lk = (v ? 'v' : 'h') + at.toFixed(2), l = m.get(lk) ?? []; m.set(lk, l);
    const p = l[l.length - 1];
    if (p && a <= p[1] + 0.6 && a >= p[0] - 0.6) p[1] = Math.max(p[1], b); else l.push([a, b]);
  };
  const clear: [HTMLElement, boolean][] = [];
  for (const { t, rows, masks } of todo) {
    const ms = masks.map((m) => { const y = (parseFloat(m.style.top) || 0) - dY; return { m, a: y, b: y + (parseFloat(m.style.height) || 0) }; }).sort((p, q) => p.a - q.a);
    const fill = (e: HTMLElement) => !/^(transparent|rgba\(\d+, \d+, \d+, 0\))$/.test(getComputedStyle(e).backgroundColor), tFill = ms.length > 0 && fill(t);
    const paint = new Set<OvlEl>(); // mặt nạ còn phải che: ô có tô nền vắt qua chỗ ngắt
    for (const { row, r, s, gap } of rows) for (const c of Array.from(row.cells)) {
      const q = c.getBoundingClientRect(); if (!q.width) continue;
      for (const { m, a, b } of ms) if (!paint.has(m) && Y(q.top) < b - 1 && Y(q.bottom) > a + 1 && (tFill || fill(c) || fill(row))) paint.add(m);
      const [eT, eR, eB, eL] = edgeCache.get(c)!.e;
      const x0 = X(q.left) - s, x1 = X(q.right) - s, y0 = Y(q.top), y1 = Y(q.bottom);
      const hid = (y: number) => ms.some((m) => y > m.a - 0.3 && y < m.b + 0.3);
      const hs = (e: Edge, y: number, pg: number) => { if (e && !hid(y)) { const d = shift(pg); put(e, false, y, x0 + d - e.w / 2, x1 + d + e.w / 2); } };
      hs(eT, y0, pageAt(y0 + (gap ? -1 : 1))); hs(eB, y1, pageAt(y1 + (gap ? 1 : -1)));
      if (gap || (!eL && !eR)) continue;
      let y = y0;
      const part = (a: number, b: number) => { if (b - a < 0.05) return; const d = shift(pageAt((a + b) / 2)); put(eL, true, x0 + d, a, b); put(eR, true, x1 + d, a, b); };
      for (const m of ms) { if (m.b <= y || m.a >= y1) continue; part(y, m.a); y = Math.max(y, m.b + 1.5 / z); }
      part(y, y1);
      void r;
    }
    // đường kẻ thật đã trong suốt: mặt nạ không còn gì để che thì bỏ nền, không thì nó che mất mép trang và khung đầu/chân trang
    for (const { m, a, b } of ms) clear.push([m, !paint.has(m) && Math.abs(shift(pageAt(a - 1))) + Math.abs(shift(pageAt(b + 1))) > 0.01]);
    // hàng ngắt qua trang: viền dưới của phần trên, viền trên của phần dưới (mặt nạ của lớp phủ vẽ theo bảng chưa dời)
    const tr = t.getBoundingClientRect(), ts = parseFloat(t.style.translate) || 0, w0 = X(tr.left) - ts, w1 = X(tr.right) - ts;
    for (const { m, a, b } of ms) {
      const e1 = edge(m.style.borderTopWidth, m.style.borderTopStyle, m.style.borderTopColor), e2 = edge(m.style.borderBottomWidth, m.style.borderBottomStyle, m.style.borderBottomColor);
      const d1 = shift(pageAt(a - 1)), d2 = shift(pageAt(b + 1));
      if (e1) put(e1, false, a + e1.w / 2, w0 + d1, w1 + d1);
      if (e2) put(e2, false, b - e2.w / 2, w0 + d2, w1 + d2);
    }
  }
  for (const { rows } of todo) for (const { row } of rows) if (row.dataset.mb === undefined) row.dataset.mb = '1'; // sau khi đo mọi bảng: đổi viền là dàn lại bảng
  clear.forEach(([m, on]) => m.classList.toggle('clear', on));
  let html = '';
  const n2 = (v: number) => +v.toFixed(2);
  seg.forEach((m, k) => {
    const [w, st, c] = k.split('|'); let d = '';
    const wz = parseFloat(w), snap = (x: number) => (Math.round((x - wz / 2) * z + fr.left) - fr.left) / z + wz / 2; // nét dọc đặt đúng điểm ảnh như viền thật
    m.forEach((l, at) => { const p = at[0] === 'v' ? snap(parseFloat(at.slice(1))) : parseFloat(at.slice(1)); for (const [a, b] of l) d += at[0] === 'v' ? `M${n2(p)} ${n2(a + dY)}V${n2(b + dY)}` : `M${n2(a)} ${n2(p + dY)}H${n2(b)}`; });
    const W = parseFloat(w), dash = st === 'dashed' ? ` stroke-dasharray="${W * 3} ${W * 3}"` : st === 'dotted' ? ` stroke-dasharray="${W} ${W}"` : '';
    html += `<path d="${d}" fill="none" stroke="${c}" stroke-width="${W}"${dash}/>`;
    if (st === 'double' && W >= 3) html += `<path d="${d}" fill="none" stroke="#fff" stroke-width="${n2(W / 3)}"/>`;
  });
  if (!html) { svg?.remove(); return; }
  if (!svg) {
    svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('class', 'pg-mbd'); svg.setAttribute('aria-hidden', 'true'); svg.setAttribute('shape-rendering', 'crispEdges');
  }
  if (svg.parentNode !== flow || (ovl && svg.compareDocumentPosition(ovl) & Node.DOCUMENT_POSITION_FOLLOWING)) flow.appendChild(svg);
  if (svgSrc.get(svg) !== html) { svg.innerHTML = html; svgSrc.set(svg, html); }
}
const svgSrc = new WeakMap<SVGSVGElement, string>();
export function clearPagination(ed: HTMLElement) {
  clearMirror(ed); clearShadeCut(ed);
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

/** gỡ khoảng chia trang nằm bên trong khối b; trả về có gỡ gì không */
function clearInside(b: HTMLElement): boolean {
  let mut = false;
  b.querySelectorAll<HTMLElement>('[data-push]').forEach((x) => { x.style.marginTop = x.dataset.omt ?? ''; delete x.dataset.push; delete x.dataset.omt; mut = true; });
  b.querySelectorAll<HTMLElement>('[data-tbq]').forEach((x) => { untbq(x); mut = true; });
  b.querySelectorAll<HTMLElement>('[data-pgva]').forEach((x) => { delete x.dataset.pgva; mut = true; });
  if (b.dataset.mirw !== undefined || b.querySelector('[data-mirw]')) { clearMirror(b); mut = true; } // bề rộng nới cho lề đối xứng: đo lại ở bề rộng thật
  const gaps = b.querySelectorAll<HTMLElement>('.pg-gap');
  if (gaps.length) { mut = true; const parents = new Set<Node>(); gaps.forEach((g) => { if (g.parentNode && !g.classList.contains('pg-gap-tr')) parents.add(g.parentNode); g.remove(); }); parents.forEach((p) => p.normalize()); }
  return mut;
}
/** Phần sắp chia lại (khối cấp cao chứa from … to, hoặc cả tài liệu) gỡ khoảng chia trang cũ NGAY, trước lần đo đầu tiên: mỗi lần đo sau khi gỡ là một lần
 *  trình duyệt dàn lại cả tài liệu (0,2–0,5 giây với bảng hơn trăm trang), gỡ trước thì đỡ được một, hai lần. */
export function preClear(ed: HTMLElement, from: HTMLElement | null, to: HTMLElement | null) {
  const top = (n: HTMLElement | null) => { let e = n && n !== ed && ed.contains(n) ? n : null; while (e && e.parentElement !== ed) e = e.parentElement; return e; };
  const a = top(from), b = top(to), sel = saveSel(ed);
  if (!a || !b) clearPagination(ed); else for (let e: Element | null = a; e; e = e.nextElementSibling) { clearInside(e as HTMLElement); if (e === b) break; }
  restoreSel(ed, sel);
}

/** Section khác bề rộng (trang ngang xen trang dọc – W29): các khối cấp cao của section s dời ngang sx và giãn thêm sw (px) để
 *  dàn theo vùng chữ của trang mình (tw = bề rộng vùng chữ section đó). Dùng lề !important qua biến CSS (.ed > [data-sx]) –
 *  lề thụt của đoạn (style margin-left/right) giữ nguyên trong thuộc tính style: lưu, hộp Đoạn văn, thước đọc đúng.
 *  cols = null: tài liệu một khổ → gỡ hết. Trả về số khối vừa đổi (0 = không đổi gì). */
export type SecCol = { sx: number; sw: number; tw: number };
export function applySecCols(ed: HTMLElement, cols: SecCol[] | null): number {
  let changed = 0;
  const kids = Array.from(ed.children) as HTMLElement[];
  // bảng căn giữa, căn phải rộng hơn vùng chữ: Word căn theo lề – thò ra đều hai bên, hoặc mép phải ở lề phải và thò sang trái (lề auto của CSS chỉ cho tràn sang phải)
  const wide = (b: HTMLElement, tw: number) => b.tagName === 'TABLE' && b.style.marginLeft === 'auto' && b.offsetWidth > tw + 0.5;
  const autoTables: { b: HTMLElement; c: SecCol }[] = [];
  /* Đọc hết rồi mới ghi: đọc lề ngay sau khi ghi khối trước thì mỗi đoạn là một lần trình duyệt dàn lại cả tài liệu (tệp 152 trang có trang
     ngang: đổi Lề, Khổ giấy đứng thêm 6–8 giây trên bản Mac) */
  const drop: HTMLElement[] = [], put: { b: HTMLElement; c: SecCol; ml: string; mr: string; pw: number; key: string; cml?: string; cmr?: string }[] = [];
  if (!cols) {
    const tw = ed.clientWidth;
    for (const b of kids) {
      if (wide(b, tw)) autoTables.push({ b, c: { sx: 0, sw: 0, tw } });
      else if (b.dataset.sx !== undefined) drop.push(b);
    }
  }
  let s = 0;
  if (cols) for (const b of kids) {
    if (b.classList.contains('pg-gap')) continue;
    const c = cols[Math.min(s, cols.length - 1)];
    if (b.classList.contains('brk') && (b.dataset.brk ?? '').startsWith('sec')) s++; // dấu ngắt thuộc section nó kết thúc
    if (!c || (Math.abs(c.sx) < 0.5 && Math.abs(c.sw) < 0.5)) { if (c && wide(b, c.tw)) autoTables.push({ b, c }); else if (b.dataset.sx !== undefined) drop.push(b); continue; }
    const ml = b.style.marginLeft, mr = b.style.marginRight;
    if (ml === 'auto') { autoTables.push({ b, c }); continue; }
    // bảng bề rộng % (tblW pct): % của vùng chữ section mình, không phải của khung soạn thảo (rộng theo trang ngang)
    const pw = b.tagName === 'TABLE' && /%$/.test(b.style.width) ? parseFloat(b.style.width) : NaN;
    const key = `${c.sx.toFixed(1)},${c.sw.toFixed(1)},${ml},${mr},${pw}`;
    if (b.dataset.sx === key) continue;
    const q: (typeof put)[number] = { b, c, ml, mr, pw, key };
    // lề của lớp kiểu (danh sách, trích dẫn…) khi đoạn không ghi lề riêng: đo một lần lúc chưa dời
    if (b.dataset.sx === undefined) { const cs = ml && mr ? null : getComputedStyle(b); q.cml = ml ? '' : cs!.marginLeft; q.cmr = mr ? '' : cs!.marginRight; }
    put.push(q);
  }
  for (const b of drop) { unSx(b); changed++; }
  for (const { b, c, ml, mr, pw, key, cml, cmr } of put) {
    if (pw >= 0) b.style.setProperty('--spw', (c.tw * pw) / 100 + 'px'); else b.style.removeProperty('--spw');
    if (cml !== undefined) { b.dataset.cml = cml; b.dataset.cmr = cmr; }
    b.style.setProperty('--oml', ml || b.dataset.cml || '0px');
    b.style.setProperty('--omr', mr || b.dataset.cmr || '0px');
    b.style.setProperty('--sx', c.sx + 'px'); b.style.setProperty('--sw', c.sw + 'px');
    b.dataset.sx = key; changed++;
  }
  // bảng căn giữa/căn phải (lề auto): căn lại trong vùng chữ của section
  autoTables.forEach(({ b, c }) => {
    // bảng căn giữa rộng theo % (Tập 6, 100,26 %): tính theo vùng chữ của section mình, không theo khung soạn thảo (đang rộng theo trang ngang)
    const pw = b.tagName === 'TABLE' && /%$/.test(b.style.width) && (Math.abs(c.sw) >= 0.5) ? parseFloat(b.style.width) : NaN;
    if (pw >= 0) { const v = (c.tw * pw) / 100 + 'px'; if (b.style.getPropertyValue('--spw') !== v) b.style.setProperty('--spw', v); } else if (b.style.getPropertyValue('--spw')) b.style.removeProperty('--spw');
    if (pw >= 0 && b.dataset.sx === undefined) b.dataset.sx = ''; // luật CSS bề rộng --spw cần data-sx, đặt trước khi đo
  });
  const widths = autoTables.map(({ b }) => b.offsetWidth);
  for (let i = 0; i < autoTables.length; i++) {
    const { b, c } = autoTables[i], w = widths[i], right = b.style.marginRight !== 'auto';
    const off = right ? c.tw - w - (parseFloat(b.style.marginRight) || 0) : (c.tw - w) / 2;
    const key = `${right ? 'r' + b.style.marginRight : 'a'}${c.sx.toFixed(1)},${c.sw.toFixed(1)},${c.tw.toFixed(1)},${Math.round(w)}`;
    if (b.dataset.sx === key) continue;
    b.style.setProperty('--oml', off + 'px'); b.style.setProperty('--omr', '0px');
    b.style.setProperty('--sx', c.sx + 'px'); b.style.setProperty('--sw', c.sw + 'px');
    b.dataset.sx = key; changed++;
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
export const stripSecCols = (html: string) => html.replace(/ data-(?:sx|cml|cmr|stf)="[^"]*"/g, '').replace(/--(?:oml|omr|sx|sw|spw|stf):\s*[^;"]*;?\s*/g, '').replace(/ style="\s*"/g, '');

/** Vừa xóa làm gộp hai đoạn (Backspace ở đầu đoạn, Delete ở cuối đoạn): dấu cách ở chỗ từng tách đoạn đã bị trình duyệt đổi thành
    dấu cách không ngắt (để còn thấy được ở cuối/đầu đoạn). Gộp lại rồi nó nằm giữa hai chữ → dòng không ngắt được ở đó và chữ
    xuống dòng khác với lúc mở lại tệp (khi lưu nó đã thành dấu cách thường). Đổi lại thành dấu cách thường khi nó đứng ngay chỗ
    con trỏ, ở đầu/cuối nút chữ (dấu hiệu do trình duyệt chèn – cùng luật với lúc lưu) và hai bên đều là chữ. Dấu cách không ngắt
    thật (Ctrl+Shift+Space, tệp Word) nằm giữa nút chữ: giữ nguyên. Trả về true nếu có đổi. */
export function softenNbspAtCaret(root: HTMLElement): boolean {
  const s = window.getSelection();
  const an = s?.anchorNode;
  if (!s || !an || !s.isCollapsed || !root.contains(an)) return false;
  const blk = (an.nodeType === 1 ? (an as Element) : an.parentElement)?.closest('p, li, h1, h2, h3, h4, h5, h6, td, th, blockquote');
  if (!blk || !root.contains(blk)) return false;
  const off = s.anchorOffset;
  const tw = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, { acceptNode: (n) => {
    if (n.nodeType === 3) return (n as Text).data ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
    const e = n as HTMLElement; return e.contentEditable === 'false' || e.classList.contains('pg-gap') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_SKIP; } });
  const texts: Text[] = []; for (let n = tw.nextNode(); n; n = tw.nextNode()) texts.push(n as Text);
  // nút chữ sát trái (li) và sát phải (ri) con trỏ; con trỏ ở giữa một nút chữ thì không có chỗ nối nào để xét
  let li = -1, ri = -1;
  if (an.nodeType === 3) {
    const k = texts.indexOf(an as Text); if (k < 0) return false;
    if (off >= (an as Text).data.length) { li = k; ri = k + 1; } else if (off === 0) { li = k - 1; ri = k; } else return false;
  } else {
    const at = an.childNodes[off] ?? null;
    ri = texts.findIndex((t) => (at ? at === t || at.contains(t) || !!(at.compareDocumentPosition(t) & Node.DOCUMENT_POSITION_FOLLOWING) : !an.contains(t) && !!(an.compareDocumentPosition(t) & Node.DOCUMENT_POSITION_FOLLOWING)));
    if (ri < 0) ri = texts.length; li = ri - 1;
  }
  const L = texts[li], R = texts[ri];
  if (!L || !R) return false;
  const word = (c: string | undefined) => !!c && !/[\s\u00a0\u200b]/.test(c);
  const fix = (t: Text, i: number) => { const a0 = s.anchorNode, o0 = s.anchorOffset; t.replaceData(i, 1, ' '); if (a0 && (s.anchorNode !== a0 || s.anchorOffset !== o0)) s.collapse(a0, o0); return true; };
  if (L.data.endsWith('\u00a0')) {
    const prev = L.data.length > 1 ? L.data[L.data.length - 2] : texts[li - 1]?.data.slice(-1);
    if (word(prev) && word(R.data[0])) return fix(L, L.data.length - 1);
  }
  if (R.data.startsWith('\u00a0')) {
    const next = R.data.length > 1 ? R.data[1] : texts[ri + 1]?.data[0];
    if (word(next) && word(L.data.slice(-1))) return fix(R, 0);
  }
  return false;
}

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

/* ---------- Độ dời chữ trong dòng và vị trí TỰ NHIÊN của hộp ----------
   Mọi đoạn/đề mục/mục danh sách được dời (position relative + top, styles.css) để chân chữ nằm trong hộp dòng như Word. Chia trang
   phải đo hộp dòng ở vị trí tự nhiên. Trước đây tắt độ dời bằng lớp .lsh-off trên cả vùng soạn thảo suốt lúc đo: mỗi lần bật rồi tắt,
   trình duyệt tính lại kiểu và bố cục của MỌI đoạn – tài liệu 130 trang (4 nghìn đoạn) mất 2 × (40–80) ms cho mỗi phím gõ. Nay đo
   nguyên trạng rồi trừ độ dời. Độ dời thật của một khối = phần nguyên 1/64 px của `top` (đơn vị bố cục của trình duyệt cắt bỏ phần
   lẻ), cộng độ dời các khối bao nó; đã đối chiếu trên các tập hồ sơ thật: khớp tuyệt đối với cách tắt lớp. Chỉ có hiệu lực trong
   một phiên đo (shSession) – ngoài phiên, shOf = 0 (tọa độ như đang hiện). */
const SH_TAG = /^(P|H[1-6]|LI)$/;
let shOwn: Map<Element, number> | null = null, shRoot: Element | null = null;
function shSession<T>(root: HTMLElement, fn: () => T): T {
  if (shOwn) return fn();
  shOwn = new Map(); shRoot = root;
  try { return fn(); } finally { shOwn = null; shRoot = null; }
}
/** tổng độ dời (px CSS) đang áp lên nút n: của chính nó và các khối bao, tới gốc phiên đo */
function shOf(n: Node | null): number {
  if (!shOwn || !n) return 0;
  let s = 0;
  for (let e = n.nodeType === 1 ? (n as Element) : n.parentElement; e && e !== shRoot; e = e.parentElement) {
    if (!SH_TAG.test(e.tagName)) continue;
    let v = shOwn.get(e);
    if (v === undefined) { const cs = getComputedStyle(e); const t = cs.position === 'relative' ? parseFloat(cs.top) : 0; v = t ? Math.trunc(t * 64) / 64 : 0; shOwn.set(e, v); }
    s += v;
  }
  return s;
}
type NatRect = { top: number; bottom: number; left: number; right: number; width: number; height: number };
/** hộp của el ở vị trí tự nhiên (tọa độ màn hình; z = tỉ lệ thu phóng). Phần tử không có hộp (ẩn): trả nguyên hộp rỗng */
function natRect(el: Element, z: number): NatRect {
  const r = el.getBoundingClientRect();
  const s = r.width || r.height || r.top ? shOf(el) * z : 0;
  return s ? { top: r.top - s, bottom: r.bottom - s, left: r.left, right: r.right, width: r.width, height: r.height } : r;
}
/** Xem nhiều trang (W18): trang xếp thành lưới bằng cột CSS (column-height = một trang + khe). Ở chỗ ngắt cột trình duyệt
    cắt bỏ lề trên (margin) của khối → khoảng "đẩy sang trang" bằng margin-top đổi thành khối đệm div.pg-gap.pg-sp đứng
    trước (khối ngay sau dấu ngắt trang: dồn lề trên vào dấu ngắt) sao cho vị trí mọi dòng y hệt bố cục một cột.
    Gọi khi đang ở bố cục một cột, ngay sau paginate; clearPagination/bản chụp lịch sử trả lại như cũ. */
export function padPushes(ed: HTMLElement, zoom?: number) {
  shSession(ed, () => padPushesIn(ed, zoom)); // đo vị trí hộp tự nhiên như lúc chia trang
}
/** Tỉ lệ thu phóng thật của vùng soạn thảo. Ước lượng "cao trên màn hình / offsetHeight" sai tới 0,5 px trên cả chiều cao (offsetHeight
    làm tròn tới px); mọi tọa độ đo đều chia cho tỉ lệ này nên cuối tài liệu 50 trang lệch tới 0,4 px, và lệch khác đi mỗi khi số trang
    đổi (phần lẻ của chiều cao vùng soạn đổi) – cùng một tài liệu chia trang hai lần cho vị trí khác nhau dưới điểm ảnh. Dùng tỉ lệ do
    giao diện đặt (hint = zoom/100) khi nó khớp ước lượng; không có thì coi là 100% khi ước lượng sát 1. */
export function exactZoom(crude: number, hint?: number): number {
  if (hint && hint > 0 && Math.abs(crude / hint - 1) < 2e-3) return hint;
  return Math.abs(crude - 1) < 5e-4 ? 1 : crude;
}
function padPushesIn(ed: HTMLElement, zoom?: number) {
  const fr = ed.getBoundingClientRect();
  const z = exactZoom(fr.height / (ed.offsetHeight || 1) || 1, zoom);
  const nat = (e: Element) => natRect(e, z);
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
    const top0 = p ? nat(p).bottom : nat(par).top + (num(pcs.borderTopWidth) + num(pcs.paddingTop)) * z;
    return { b, gap: (nat(b).top - top0) / z, mbPrev: p ? num(getComputedStyle(p).marginBottom) : 0, hasPrev: !!p, mt0: b.style.marginTop };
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
  const brs: HTMLElement[] = [];
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) => {
      if (n.nodeType === 3) return (n.textContent ?? '').trim() ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
      const e = n as HTMLElement;
      if (e.tagName === 'BR') { brs.push(e); return NodeFilter.FILTER_SKIP; }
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
    const s = list.length ? shOf(n) : 0; // về vị trí tự nhiên (trong phiên đo)
    for (const rc of Array.from(list)) if (rc.height >= 1) rects.push({ top: (rc.top - fr.top) / z - s, bottom: (rc.bottom - fr.top) / z - s });
  }
  rects.sort((a, b) => a.top - b.top);
  const lines: Line[] = [];
  for (const rc of rects) {
    const L = lines[lines.length - 1];
    if (L && rc.top < L.bottom - 2) { L.bottom = Math.max(L.bottom, rc.bottom); L.top = Math.min(L.top, rc.top); }
    else lines.push({ top: rc.top, bottom: rc.bottom });
  }
  // dòng trống do nhiều dấu xuống dòng (Shift+Enter) liền nhau: cũng là dòng như Word – không tính thì đoạn kết thúc bằng loạt dấu xuống
  // dòng không ngắt được, tràn qua chân trang và đẩy chữ sau đè lên đầu trang kế
  if (brs.length > 1) {
    let add = false;
    for (const b of brs) {
      const p = b.parentElement!.closest('p, li, h1, h2, h3, h4, h5, h6, td, th, div'); if (!p || !el.contains(p) || (!p.textContent!.trim() && p.querySelectorAll('br').length < 2)) continue;
      const rc = b.getBoundingClientRect(); if (rc.height < 1) continue;
      const s = shOf(b), top = (rc.top - fr.top) / z - s, bottom = (rc.bottom - fr.top) / z - s;
      if (lines.some((L) => top < L.bottom - 2 && bottom > L.top + 2)) continue;
      lines.push({ top, bottom }); add = true;
    }
    if (add) lines.sort((x, y) => x.top - y.top);
  }
  return lines;
}
/** Vị trí DOM bắt đầu dòng có mép trên ≈ lineTop */
function positionOfLine(el: HTMLElement, lineTop: number, fr: DOMRect, z: number): { node: Node; offset: number } | null {
  const y0 = lineTop - 0.5, above = lineTop * z + fr.top - 60; // khối có đáy trên mức này nằm hẳn phía trên dòng cần tìm
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, {
    acceptNode: (n) => {
      if (n.nodeType === 3) return (n as Text).length ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
      const e = n as HTMLElement;
      // mục lục, danh sách dài hàng nghìn mục: bỏ qua cả mục nằm phía trên, không đo từng chữ của nó (444 trang đề mục: 17 giây mỗi lần chia trang)
      if (/^(P|LI|UL|OL|H[1-6]|TR|TABLE|DIV)$/.test(e.tagName)) { const b = e.getBoundingClientRect(); if (b.height > 0 && b.bottom < above) return NodeFilter.FILTER_REJECT; }
      if (e.dataset.anc !== undefined && FLOAT_WRAP.test(e.dataset.wrap ?? '')) return NodeFilter.FILTER_REJECT;
      if ((e.tagName === 'BR' || e.matches(INLINE_OBJ))) return NodeFilter.FILTER_ACCEPT;
      if (e.classList.contains('pg-gap') || e.classList.contains('obj-layer') || e.getAttribute('contenteditable') === 'false') return NodeFilter.FILTER_REJECT;
      return NodeFilter.FILTER_SKIP;
    },
  });
  const r = rng(1);
  let s = 0; // độ dời chữ trong dòng của nút đang xét (tọa độ so sánh là vị trí tự nhiên như linesOf)
  // ký tự đầu dòng: WebKit trả hai khung, khung đầu rỗng nằm cuối dòng TRÊN → lấy khung cuối (lấy khung đầu thì khoảng sang trang chèn trễ một ký tự,
  // cắt đôi chữ, trang in và màn hình trên Mac có dòng bị giãn hoặc chữ tràn qua mép trang)
  const topOf = (t: Text, o: number): number | null => { r.setStart(t, o); r.setEnd(t, Math.min(t.data.length, o + 1)); const q = r.getClientRects(), rc = q[q.length - 1]; return rc && rc.height >= 1 ? (rc.top - fr.top) / z - s : null; };
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    s = shOf(n);
    if (n.nodeType === 1) {
      const rc = (n as HTMLElement).getBoundingClientRect();
      if ((rc.top - fr.top) / z - s >= y0 && rc.height >= 1) return { node: n, offset: -1 };
      continue;
    }
    const t = n as Text;
    r.selectNodeContents(t);
    const rcs = Array.from(r.getClientRects()).filter((x) => x.height >= 1);
    if (!rcs.length) continue;
    const last = Math.max(...rcs.map((x) => (x.bottom - fr.top) / z - s));
    if (last <= lineTop + 0.5) continue; // cả nút nằm trên dòng cần tìm
    const firstTop = Math.min(...rcs.map((x) => (x.top - fr.top) / z - s));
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
  | { kind: 'trgap'; row: HTMLTableRowElement; height: number; target: number; gap?: HTMLTableRowElement; grp?: number; cell?: Element; pg?: number }
  /** phần nối sang trang của hàng bị ngắt thấp hơn chiều cao tối thiểu của hàng: khối đệm cuối ô (Word giữ chiều cao tối thiểu cho phần nối) */
  | { kind: 'rpad'; cell: HTMLElement; height: number; gap?: HTMLElement; first?: boolean; block?: boolean }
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
/** chú thích cuối trang: trang chứa từng số tham chiếu (sup.fnref) theo lần chia trang gần nhất – vùng chú thích ở chân trang nào */
const FN_PG = new WeakMap<HTMLElement, Map<HTMLElement, number>>();
export const fnPageMap = (ed: HTMLElement): Map<HTMLElement, number> => FN_PG.get(ed) ?? new Map();
/** kết quả lần chia trang trước của từng vùng soạn thảo: khối bắt đầu trang → số trang; số trang; trang đầu từng section */
const LAST = new WeakMap<HTMLElement, { start: Map<HTMLElement, number>; n: number; starts: SecStart[] }>();
/** trang đầu của từng section ở lần chia trang gần nhất (vẽ trang đúng khổ, đầu/chân trang theo section) */
export const lastSecStarts = (ed: HTMLElement): SecStart[] => LAST.get(ed)?.starts ?? [{ pg: 0, sec: 0 }];
/** dòng của Word cao hơn dòng của trình duyệt ~0,01 px (đo trên PDF Word): độ dồn theo px tính từ lề trên – chỉ dùng cho dòng trong ô bảng */
const W_DRIFT = 0.0006;
/** chiều cao dòng (px) theo chính chữ trong đoạn: thẻ đoạn có thể mang cỡ nhỏ hơn chữ của nó */
function textLh(el: HTMLElement): number {
  let lh = parseFloat(getComputedStyle(el).lineHeight) || 0, last: HTMLElement | null = null;
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  for (let t = w.nextNode(); t; t = w.nextNode()) {
    const pe = t.parentElement!; if (pe === last) continue; last = pe;
    if (!pe.closest('sup, sub, .pg-gap, .hid')) lh = Math.max(lh, parseFloat(getComputedStyle(pe).lineHeight) || 0);
  }
  return lh;
}
/** Phần trình duyệt làm tròn cụt chiều cao dòng (đơn vị 1/64 px): số px mà các dòng của đoạn el thấp hơn chiều cao đúng (số dòng × line-height).
 *  Word cộng chiều cao đúng, nên tới cuối trang dòng của Word thấp hơn 0,3–0,9 px so với chỗ trình duyệt đặt. */
function lineLoss(el: HTMLElement, z: number): number {
  if (el.querySelector('p, li, h1, h2, h3, h4, h5, h6')) { let s = 0; el.querySelectorAll<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6').forEach((e) => { if (!e.querySelector('p, li')) s += lineLoss(e, z); }); return s; }
  const cs = getComputedStyle(el); if (cs.display === 'none') return 0;
  const lh = textLh(el);
  if (!(lh > 4)) return 0;
  let h = el.getBoundingClientRect().height / z - (parseFloat(cs.paddingTop) || 0) - (parseFloat(cs.paddingBottom) || 0) - (parseFloat(cs.borderTopWidth) || 0) - (parseFloat(cs.borderBottomWidth) || 0);
  el.querySelectorAll<HTMLElement>('.pg-gap').forEach((g) => { h -= g.getBoundingClientRect().height / z; });
  const n = Math.round(h / lh);
  if (n < 1) return 0;
  const d = n * lh - h;
  return d >= -n * 0.004 - 0.02 && d <= n * 0.04 + 0.02 ? d : n * 0.01; // dòng có hình hoặc nhiều cỡ chữ: lấy mức trung bình
}
/** Trình duyệt đặt khung chữ ở tọa độ nguyên trong hộp dòng (làm tròn xuống), nên phần trống dưới chữ lớn hơn nửa khoảng giãn 0,1–0,9 px tùy cỡ chữ:
 *  số px phải cộng thêm vào (đáy khung chữ + nửa khoảng giãn) để ra đúng đáy hộp dòng. last = dòng cuối của đoạn own (tọa độ đo). */
function boxDelta(own: HTMLElement, ownTop: number, ownH: number, first: { top: number; bottom: number }, last: { top: number; bottom: number }): number {
  const lh = textLh(own);
  const cs = getComputedStyle(own);
  const n = (v: string) => parseFloat(v) || 0, ok = (d: number) => d > -0.6 && d < 1.2;
  const d = ownTop + ownH - n(cs.paddingBottom) - n(cs.borderBottomWidth) - last.bottom - (lh - (last.bottom - last.top)) / 2;
  if (ok(d)) return d;
  const e = (lh - (first.bottom - first.top)) / 2 - (first.top - ownTop - n(cs.paddingTop) - n(cs.borderTopWidth)); // dòng cuối khác thường: theo dòng đầu
  return ok(e) ? e : 0.45;
}
/** ngưỡng giữ dòng cuối trang (px) khi so chỗ còn lại tính theo chiều cao đúng của Word – đo trên PDF Word, xem exactRoom */
const EDGE_TOL = 0.3;
/** phần hụt chiều cao dòng lớn nhất trong một trang (px) – xem lineLoss */
const LOSS_MAX = 2.5;
/** w:contextualSpacing của kiểu riêng (data-csp = tên kiểu): bỏ khoảng cách chỉ giữa hai đoạn cùng kiểu – sinh luật CSS theo các kiểu có trong tài liệu */
let cspKeys = '';
/** phần tử khớp sel trong các khối gốc (kể cả chính khối gốc), theo thứ tự tài liệu; roots trống = cả root */
function within<T extends HTMLElement = HTMLElement>(root: ParentNode, roots: HTMLElement[] | null | undefined, sel: string): T[] {
  if (!roots) return Array.from(root.querySelectorAll<T>(sel));
  const out: T[] = [];
  for (const r of roots) { if (r.matches(sel)) out.push(r as T); r.querySelectorAll<T>(sel).forEach((e) => out.push(e)); }
  return out;
}
/** chia trang vừa ghi thật vào nội dung (cỡ chữ của thẻ đoạn, giãn dòng theo phông): bản chụp Hoàn tác phải lấy lại (history.quiet) */
export const wrote = { on: false };
/** Đoạn vừa sửa: dòng đơn theo phông của chính chữ trong đoạn như lúc đọc tệp (docx-read) – đổi phông, đặt kiểu có phông khác phông tài liệu
 *  thì chiều cao dòng đổi ngay, không đợi lưu rồi mở lại mới nhảy (đề mục Calibri Light trong tài liệu Times New Roman: thiếu 1,3 px) */
export function syncFontLines(ed: HTMLElement, roots: HTMLElement[] | null, wcOff = false) {
  if (!roots) return;
  const ecs = getComputedStyle(ed), docF = parseFloat(ecs.getPropertyValue('--lhf')) || DEFAULT_LHF, dm = fontVMetrics(ecs.fontFamily);
  for (const el of within(ed, roots, 'p, li, h1, h2, h3, h4, h5, h6')) {
    if (el.closest('.toc, .kobj, .wsh, .pg-ovl') || el.querySelector('p, li')) continue;
    if (wcOff && !el.dataset.wc && !el.dataset.ox) { el.dataset.wc = '0'; wrote.on = true; }
    let f = 0, fam = '', mn = Infinity;
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let t: Node | null; (t = w.nextNode());) {
      const pe = t.parentElement!;
      if (!(t.nodeValue ?? '').replace(/\u200b/g, '') || pe.closest('.pg-gap, .tabst, .kobj, .eq, .hid, .hpm, del, .chart, svg')) continue; // chữ trong hình biểu đồ không phải chữ của đoạn
      const tcs = getComputedStyle(pe), ff = tcs.fontFamily, x = fontLineFactor(ff);
      if (!pe.closest('sup, sub')) mn = Math.min(mn, parseFloat(tcs.fontSize) || Infinity);
      if (x > f) { f = x; fam = ff; }
    }
    if (!f) continue; // đoạn rỗng: giữ theo dấu đoạn đã đọc
    // mọi chữ nhỏ hơn cỡ của thẻ đoạn (vừa giảm cỡ chữ): khung dòng của thẻ đoạn vẫn cao theo cỡ cũ, trong khi Word và lần mở lại tính theo
    // chữ thật → hạ cỡ thẻ đoạn xuống cỡ chữ nhỏ nhất
    if (el.tagName === 'P' && isFinite(mn) && mn < parseFloat(getComputedStyle(el).fontSize) - 0.05) {
      const kids = Array.from(el.childNodes).filter((k) => k.nodeType === 3 && (k.nodeValue ?? '').replace(/\u200b/g, ''));
      if (!kids.length) {
        const pt = Math.round(mn * 0.75 * 100) / 100, m = el.dataset.mrpr;
        el.style.fontSize = pt + 'pt'; wrote.on = true;
        // cỡ dấu đoạn đi cùng (Word đổi cỡ trọn đoạn/trọn ô thì dấu đoạn đổi theo): hàng chèn theo mẫu đoạn này, dòng trống sau khi xóa chữ
        if (m) el.dataset.mrpr = m.replace(/(<w:sz(?:Cs)? [^>]*w:val=")(\d+)/g, (_, a, v) => a + Math.min(+v, Math.round(pt * 2)));
      }
    }
    const own = parseFloat(el.style.getPropertyValue('--lhf')) || docF;
    if (Math.abs(own - f) < 0.005) continue;
    wrote.on = true;
    ['--lhf', '--lfa', '--lfd', '--lwa'].forEach((k) => el.style.removeProperty(k));
    if (Math.abs(f - docF) < 0.005) { if (el.style.lineHeight.replace(/\s/g, '') === LH_OWN.replace(/\s/g, '')) el.style.lineHeight = ''; }
    else {
      const h0 = getComputedStyle(el).lineHeight;
      el.style.setProperty('--lhf', String(f));
      if (!el.style.lineHeight && getComputedStyle(el).lineHeight === h0) el.style.lineHeight = LH_OWN; // giãn dòng thừa hưởng từ vùng soạn thảo
    }
    const fm = fontVMetrics(fam);
    if (fm && (!dm || fm.a !== dm.a || fm.w !== dm.w)) for (const [k, v] of Object.entries(vmetricVars(fm))) el.style.setProperty(k, v);
    if (!el.getAttribute('style')) el.removeAttribute('style');
  }
}
export function syncCspRules(root: ParentNode, roots?: HTMLElement[] | null) {
  const ks = new Set<string>();
  within(root, roots, '[data-csp]').forEach((e) => { const v = e.getAttribute('data-csp'); if (v && v !== '1') ks.add(v); });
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
      + `.ed ${U}:has(> ${L}:last-child) + p${a}:not([data-push])${T}` // đoạn thường ngay sau mục cuối của danh sách cùng kiểu
      + `.ed ${L}:has(+ ${B}) ${U}:last-child > ${L}:last-child${M}.ed ${U}:has(+ ${B}) > ${L}:last-child${M}.ed ${U}:has(+ ${B}) ${U}:last-child > ${L}:last-child${M}`
      + `.ed ${U}:has(+ ${U} > ${L}:first-child) > ${L}:last-child${M}`;
  }).join('\n');
}
/** Đoạn có w:contextualSpacing đứng cạnh đoạn CÙNG KIỂU không bật tùy chọn đó: Word bỏ cả khoảng cách giữa hai đoạn (khoảng cách sau/trước
 *  của cả hai bên), không chỉ phần của đoạn bật. Đo trên PDF Word của BC KTKT trang 28: mục "➢ Đề xuất lựa chọn…" (kiểu Normal, bật riêng
 *  tại đoạn) cách đoạn Normal kế tiếp đúng một dòng, và sát bảng đứng trước (đoạn cuối trong bảng cũng kiểu Normal). Luật CSS sẵn có chỉ
 *  xử lý hai đoạn cùng bật → đánh dấu data-cspz ("t" bỏ lề trên, "b" bỏ lề dưới) cho đoạn bật và đoạn kề nó. */
/** Ảnh "Trên và dưới" lệch xuống so với đoạn neo (docx-read dựng bằng khối nổi hết bề ngang): Word đẩy đoạn kế tiếp xuống sát đáy ảnh kể cả
    khi đoạn đó trống. Dòng trống của HTML không tránh khối nổi nên đánh dấu đoạn trống ngay sau đoạn neo (data-tbc → clear: both). */
export function markTbClear(root: ParentNode) {
  const want = new Set<Element>();
  const noText = (e: Element) => { let t = e.textContent ?? ''; e.querySelectorAll('.kobj').forEach((k) => { t = t.replace(k.textContent ?? '', ''); }); return !t.replace(/[\u200B\s]/g, ''); };
  root.querySelectorAll<HTMLElement>('[style*="shape-outside"]').forEach((f) => {
    if (f.style.clear !== 'both' || !f.style.float) return;
    const p = f.closest('p, li, h1, h2, h3, h4, h5, h6'); if (!p || !noText(p)) return;
    let n = p.nextElementSibling; while (n && n.classList.contains('pg-gap')) n = n.nextElementSibling;
    if (n && n.tagName === 'P' && noText(n) && !n.querySelector('img, svg, .kobj, table')) want.add(n);
  });
  root.querySelectorAll('[data-tbc]').forEach((e) => { if (!want.has(e)) e.removeAttribute('data-tbc'); });
  want.forEach((e) => { if (!e.hasAttribute('data-tbc')) e.setAttribute('data-tbc', '1'); });
}
export function markCtxNeighbors(root: ParentNode, roots?: HTMLElement[] | null) {
  const isPara = (e: Element | null): e is HTMLElement => !!e && /^(P|LI)$/.test(e.tagName);
  const skip = (e: Element) => e.classList.contains('pg-gap');
  const lastLeaf = (e: Element | null): [HTMLElement | null, boolean] => {
    let inTbl = false;
    for (let n = e; n;) {
      if (n.tagName === 'TABLE') { const tb = n as HTMLTableElement, r = tb.rows[tb.rows.length - 1], c = r?.cells[r.cells.length - 1]; inTbl = true; n = c?.lastElementChild ?? null; continue; }
      if (/^(UL|OL)$/.test(n.tagName)) { n = n.lastElementChild; continue; }
      if (n.tagName === 'LI') { const sub = n.lastElementChild; if (sub && /^(UL|OL)$/.test(sub.tagName)) { n = sub; continue; } }
      return [isPara(n) ? n : null, inTbl];
    }
    return [null, inTbl];
  };
  const prevLeaf = (e: HTMLElement): [HTMLElement | null, boolean] => {
    let n = e.previousElementSibling;
    while (n && skip(n)) n = n.previousElementSibling;
    if (n) return lastLeaf(n);
    const pa = e.parentElement;
    if (pa && /^(UL|OL)$/.test(pa.tagName)) return pa.parentElement?.tagName === 'LI' ? [pa.parentElement as HTMLElement, false] : prevLeaf(pa);
    return [null, false];
  };
  const firstLeaf = (e: Element | null): [HTMLElement | null, boolean] => {
    let inTbl = false;
    for (let n = e; n;) {
      if (n.tagName === 'TABLE') { inTbl = true; n = (n as HTMLTableElement).rows[0]?.cells[0]?.firstElementChild ?? null; continue; }
      if (/^(UL|OL)$/.test(n.tagName)) { n = n.firstElementChild; continue; }
      return [isPara(n) ? n : null, inTbl];
    }
    return [null, inTbl];
  };
  const nextLeaf = (e: HTMLElement): [HTMLElement | null, boolean] => {
    if (e.tagName === 'LI') { const sub = e.lastElementChild; if (sub && /^(UL|OL)$/.test(sub.tagName)) return firstLeaf(sub); }
    for (let cur: HTMLElement | null = e; cur;) {
      let n = cur.nextElementSibling;
      while (n && skip(n)) n = n.nextElementSibling;
      if (n) return firstLeaf(n);
      const pa: HTMLElement | null = cur.parentElement;
      if (!pa || !/^(UL|OL|LI)$/.test(pa.tagName)) return [null, false];
      cur = pa;
    }
    return [null, false];
  };
  const same = (e: HTMLElement, n: HTMLElement) => {
    if (n.hasAttribute('data-csp') || n.hasAttribute('data-outline') || n.classList.contains('title') || n.classList.contains('caption')) return false;
    const k = e.dataset.csp!;
    return k === '1' ? !n.dataset.ps : n.dataset.ps === k;
  };
  const want = new Map<HTMLElement, string>();
  const add = (e: HTMLElement, f: string) => { const v = want.get(e) ?? ''; if (!v.includes(f)) want.set(e, v + f); };
  const cands = new Set<HTMLElement>(within(root, roots, '[data-csp]'));
  const scope = new Set<HTMLElement>(within(root, roots, '[data-cspz]'));
  if (roots) for (const r of roots) for (const [n] of [prevLeaf(r), nextLeaf(r)]) if (n) { scope.add(n); if (n.hasAttribute('data-csp')) cands.add(n); }
  for (const e of cands) {
    if (!isPara(e)) continue;
    const [pv, pvT] = prevLeaf(e), [nx, nxT] = nextLeaf(e);
    if (pv) scope.add(pv); if (nx) scope.add(nx);
    if (pv && same(e, pv)) { add(e, 't'); if (!pvT) add(pv, 'b'); }
    if (nx && same(e, nx)) { add(e, 'b'); if (!nxT) add(nx, 't'); }
  }
  for (const e of scope) if (!want.has(e) && e.hasAttribute('data-cspz') && !(roots && e.hasAttribute('data-csp') && !cands.has(e))) e.removeAttribute('data-cspz');
  for (const [e, f] of want) { const v = f.split('').sort().join(' '); if (e.getAttribute('data-cspz') !== v) e.setAttribute('data-cspz', v); }
}
/** Khúc chữ chỉ gồm dấu cách không tính vào chiều cao dòng (Word): dấu cách cỡ lớn hơn chữ quanh nó (hay gặp khi đoạn mang kiểu cỡ 18
 *  mà chữ đặt riêng cỡ 14, còn sót một dấu cách không đặt cỡ) không làm dòng cao thêm; trình duyệt thì tính hộp của nó.
 *  Đo trên PDF Word của E-HSMT trang 94: dòng chứa dấu cách cỡ 18 vẫn cách đều 23,6 px như các dòng cỡ 14; tính cả hộp thì dòng cao
 *  thêm 5 px, đoạn ngắt trang ở cuối trang rơi sang trang sau thành một trang trắng. */
export function markSpaceRuns(root: ParentNode, roots?: HTMLElement[] | null) {
  within(root, roots, 'span[style*="font-size"], span[data-wsr]').forEach((x) => {
    const t = x.firstChild;
    const ws = !!t && t === x.lastChild && t.nodeType === 3 && (t as Text).data.length <= 8 && /^ +$/.test((t as Text).data);
    if (ws) { if (!x.hasAttribute('data-wsr')) x.setAttribute('data-wsr', ''); } else if (x.hasAttribute('data-wsr')) x.removeAttribute('data-wsr');
  });
}
/** Ảnh nội dòng rộng hơn hẳn vùng chữ (vừa đổi khổ giấy, xoay trang): khung ảnh bị max-width:100% bóp bề ngang còn chiều cao giữ nguyên nên
 *  hình méo → co chiều cao theo đúng tỉ lệ (--ih, chỉ để hiển thị; cỡ thật của ảnh vẫn nằm ở width/height). Hụt dưới 15 % thì giữ chiều cao
 *  như Word: tệp vốn có ảnh nhỉnh hơn vùng chữ vẫn dàn trang đúng. */
export function fitWideImages(root: ParentNode, roots?: HTMLElement[] | null) {
  const w: [HTMLElement, string][] = [];
  within(root, roots, 'img[style*="max-width"]').forEach((x) => {
    const W = parseFloat(x.style.width), H = parseFloat(x.style.height);
    if (!(W > 0 && H > 0) || !x.style.width.endsWith('px') || !x.style.height.endsWith('px')) return;
    const k = x.offsetWidth ? x.offsetWidth / W : 1, v = k < 0.85 ? `${(H * k).toFixed(1)}px` : '';
    if (x.style.getPropertyValue('--ih') !== v) w.push([x, v]);
  });
  w.forEach(([x, v]) => (v ? x.style.setProperty('--ih', v) : x.style.removeProperty('--ih')));
}
/** Ô có w:hideMark (Word: bỏ dấu kết thúc ô khi tính chiều cao hàng): MỘT đoạn trống cuối ô, ngay sau đoạn có chữ, không chiếm chỗ.
 *  Đo trên PDF Word 365 của E-HSMT (hàng tiêu đề Chương V, bảng chữ ký trang 96). Ô kết thúc bằng NHIỀU đoạn trống thì giữ nguyên:
 *  Phụ lục 3 trang 156 (chữ + 3 đoạn trống) Word vẫn tính đủ 4 đoạn. E-HSMT Chương V: hàng tiêu
 *  đề "Danh mục / hàng hóa / (đoạn trống)" cao 2 dòng ở Word, 3 dòng nếu tính cả đoạn trống – lặp ở đầu mỗi trang nên mỗi trang lệch 1 dòng */
export function markHiddenMarks(root: ParentNode, roots?: HTMLElement[] | null) {
  within(root, roots, 'td[data-hm], th[data-hm]').forEach((td) => {
    const last = td.lastElementChild as HTMLElement | null;
    for (const p of Array.from(td.children) as HTMLElement[]) {
      const z = p === last && p !== td.firstElementChild && !!p.previousElementSibling?.textContent && p.tagName === 'P' && !p.textContent && !p.querySelector('img,svg,canvas,table,.kobj,.eq,.wsh,.brk');
      if (z) { if (!p.hasAttribute('data-hmz')) p.setAttribute('data-hmz', ''); } else if (p.hasAttribute('data-hmz')) p.removeAttribute('data-hmz');
    }
  });
  // Đoạn trống bắt buộc sau bảng lồng ở cuối ô: Word cũng không tính chiều cao (tệp mẫu 02 trang 19). Đang đặt con trỏ trong đoạn thì hiện lại để gõ
  const at = window.getSelection()?.anchorNode ?? null;
  within(root, roots, 'td, th').forEach((td) => {
    const p = td.lastElementChild as HTMLElement | null;
    if (p?.tagName !== 'P' || p.previousElementSibling?.tagName !== 'TABLE') return;
    const z = !p.textContent && !p.querySelector('img,svg,canvas,table,.kobj,.eq,.wsh,.brk') && !(at && p.contains(at));
    if (z !== p.hasAttribute('data-hmz')) p.toggleAttribute('data-hmz', z);
  });
}
/** đoạn/đề mục đánh số đang rỗng: số (::before) thả nổi để con trỏ nháy SAU số như Word (WebKit đặt con trỏ trước nội dung ::before của dòng rỗng) */
export function markBlankNumbered(root: ParentNode, roots?: HTMLElement[] | null) {
  within(root, roots, ':is(h1,h2,h3,h4,h5,h6,p,li)[data-sn], :is(h1,h2,h3,h4,h5,h6), [data-ps], [data-outline], li').forEach((el) => {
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
/** Tỉ lệ thu phóng của el (px màn hình / px CSS). So với bề rộng tính theo kiểu (có phần lẻ): offsetWidth làm tròn tới px nên lệch
    ~0,1% – đủ để chữ sau tab căn phải sát lề phải bị tràn xuống dòng (danh mục hình Tập 7) */
export function zoomOf(el: HTMLElement): number {
  const r = el.getBoundingClientRect(), cs = getComputedStyle(el), w = parseFloat(cs.width), n = (v: string) => parseFloat(v) || 0;
  if (!(w > 0) || !(r.width > 0)) return el.offsetWidth && r.width ? r.width / el.offsetWidth : 1;
  const full = cs.boxSizing === 'border-box' ? w : w + n(cs.paddingLeft) + n(cs.paddingRight) + n(cs.borderLeftWidth) + n(cs.borderRightWidth);
  const z = r.width / full;
  return Math.abs(z - 1) < 0.0005 ? 1 : z;
}
/** Khoảng hở nhỏ nhất (px) giữa chữ và điểm dừng để còn dừng ở đó. Giữa dòng: Word dừng dù chỉ hở 0,46 px (0,35 pt, "14.1." trong mục lục BCKTKT)
    → chỉ trừ sai số đo. Điểm dừng ở sát lề phải: chữ đã kín dòng (hở 0,44 px, "Hình 2" danh mục hình, có PDF Word) thì Word đưa dấu tab xuống dòng dưới */
const TAB_EPS = 0.15, TAB_EPS_EDGE = 0.5;
/** Vị trí ĐÚNG (px từ lề trái vùng chữ) của dấu tab thứ r: đầu dòng, hoặc mép phải tab trước, cộng bề rộng chữ đo theo phông.
    null: chữ trước tab nằm nhiều dòng, có ảnh hay chữ trình bày đặc biệt → dùng số đo màn hình */
function exactTabX(g: { blk: HTMLElement; tabs: HTMLElement[]; ref: number }, r: number, z: number): number | null {
  const rg = document.createRange(), t = g.tabs[r], prev = g.tabs[r - 1], tr = t.getBoundingClientRect();
  if (prev) rg.setStartAfter(prev); else rg.setStart(g.blk, 0);
  rg.setEndBefore(t);
  const box = rg.cloneContents(); if (box.querySelector('img, svg, canvas, table, br, [contenteditable="false"]')) return null;
  const tw = document.createTreeWalker(g.blk, NodeFilter.SHOW_TEXT);
  let x: number | null = prev ? (prev.getBoundingClientRect().right - g.ref) / z : null, w = 0;
  if (prev && Math.abs(prev.getBoundingClientRect().top - tr.top) > tr.height / 2) return null;
  for (let n = tw.nextNode() as Text | null; n; n = tw.nextNode() as Text | null) {
    if (!n.data || !rg.intersectsNode(n) || t.contains(n) || prev?.contains(n)) continue;
    if (t.compareDocumentPosition(n) & Node.DOCUMENT_POSITION_FOLLOWING) break;
    const q = document.createRange(); q.selectNodeContents(n);
    const rs = q.getClientRects(); if (!rs.length) continue; // chữ ẩn
    if (rs.length > 1 || Math.abs(rs[0].bottom - tr.bottom) > tr.height) return null;
    const e = exactRun(n.data.replace(/\u200b/g, ''), getComputedStyle(n.parentElement!)); if (e === null) return null;
    x ??= (rs[0].left - g.ref) / z;
    w += e;
  }
  return x === null ? null : x + w;
}
/** Dấu tab như Word: chữ sau tab bắt đầu ở điểm dừng kế tiếp tính từ LỀ TRÁI vùng chữ (cột/ô bảng), không phải từ thụt lề đoạn.
    Thứ tự: điểm dừng riêng của đoạn (data-tabs, cm) lớn hơn vị trí hiện tại; thụt treo (text-indent âm) có điểm dừng ngầm tại thụt
    trái; hết điểm dừng riêng thì theo điểm dừng mặc định (w:defaultTabStop, biến --dtab trên .doc) – điểm dừng mặc định nằm trước
    điểm dừng riêng cuối cùng bị bỏ. Căn phải/giữa: đoạn chữ sau tab (tới tab kế hoặc hết dòng) kết thúc/căn giữa tại điểm dừng.
    Bề rộng tab phụ thuộc tab trước trong cùng đoạn → tính theo lượt: lượt r đo tab thứ r của mọi đoạn rồi ghi một lần. */
export function layoutTabs(ed: HTMLElement, only?: ((blk: HTMLElement) => boolean) | null, roots?: HTMLElement[] | null) {
  const all = within(ed, roots, '.tabst');
  if (!all.length) return;
  const dtab = parseFloat(getComputedStyle(ed).getPropertyValue('--dtab')) || 48;
  const z = zoomOf(ed);
  const CM = 96 / 2.54;
  type Stop = { pos: number; align: string; leader: string };
  type G = { blk: HTMLElement; tabs: HTMLElement[]; stops: Stop[]; ref: number; hang: number; right: number };
  const groups = new Map<HTMLElement, G>();
  for (const t of all) {
    const row = t.closest<HTMLElement>('.toc-row');
    if (!row && t.parentElement?.closest('[contenteditable="false"]')) continue;
    const blk = row ?? t.parentElement?.closest<HTMLElement>('p, li, h1, h2, h3, h4, h5, h6');
    if (!blk || !ed.contains(blk)) continue;
    let g = groups.get(blk);
    if (!g && only && !only(blk)) continue;
    if (!g) {
      let stops: Stop[] = [];
      try { stops = (JSON.parse(blk.dataset.tabs ?? '[]') as Stop[]).map((x) => ({ ...x, pos: x.pos * CM })).sort((a, b) => a.pos - b.pos); } catch { /* không có */ }
      // gốc đo: lề trái vùng chữ – mép trong ô bảng, hoặc mép khối cấp đầu trừ thụt lề riêng của nó (giữ độ dời section --sx)
      const cell = blk.closest<HTMLElement>('td, th');
      let ref: number;
      if (cell && ed.contains(cell)) { const cs = getComputedStyle(cell); ref = cell.getBoundingClientRect().left + (parseFloat(cs.borderLeftWidth) / (cs.borderCollapse === 'collapse' ? 2 : 1) + parseFloat(cs.paddingLeft)) * z; } // viền gộp: ô chỉ chứa nửa bề dày viền
      else {
        let a: HTMLElement = blk; while (a.parentElement && a.parentElement !== ed) a = a.parentElement;
        const sx = parseFloat(a.style.getPropertyValue('--sx')) || 0;
        ref = a.getBoundingClientRect().left - (parseFloat(getComputedStyle(a).marginLeft) - sx) * z;
        // dòng/mục dời riêng theo lề đối xứng (translate trên chính nó, không phải trên khối cấp đầu): gốc đo dời theo
        for (let e: HTMLElement | null = blk; e && e !== a; e = e.parentElement) ref += (parseFloat(e.style.translate) || 0) * z;
      }
      const bcs = getComputedStyle(blk);
      const ti = parseFloat(bcs.textIndent) || 0;
      const hang = ti < 0 ? (blk.getBoundingClientRect().left - ref) / z + parseFloat(bcs.borderLeftWidth) + parseFloat(bcs.paddingLeft) : -1;
      const right = (blk.getBoundingClientRect().right - ref) / z - (parseFloat(bcs.paddingRight) || 0) - (parseFloat(bcs.borderRightWidth) || 0); // mép phải vùng chữ của đoạn
      // mục lục: số trang căn phải tại điểm dừng tab phải của dòng (kiểu TOC n/tab riêng); thiếu hoặc vượt lề phải → lề phải vùng chữ
      if (row) {
        const ld = Array.from(row.querySelector('.toc-d')?.classList ?? []).find((x) => /^(dots|dash|line|none)$/.test(x)) ?? 'dots';
        if (!stops.some((x) => x.align === 'right')) stops.push({ pos: right, align: 'right', leader: ld });
      }
      // (cả dòng mục lục đọc như đoạn thường: trường mục lục đã mất, chỉ còn liên kết _Toc)
      if (row || blk.querySelector(':scope a[href^="#_Toc"]')) for (const x of stops) if (x.align === 'right' && x.pos > right) x.pos = right;
      g = { blk, tabs: [], stops, ref, hang, right };
      groups.set(blk, g);
    }
    g.tabs.push(t);
  }
  if (!groups.size) return;
  for (const g of groups.values()) for (const t of g.tabs) t.style.width = '0px';
  const rg = document.createRange();
  // Đoạn căn đều có tab ở giữa dòng, sau nhiều chữ: Word chọn điểm dừng theo khoảng cách chữ TỰ NHIÊN (chỉ chữ sau tab được giãn). Đo khi dòng đang
  // giãn thì chữ trước tab vượt quá điểm dừng, tab nhảy sang điểm dừng kế và đẩy chữ cuối dòng xuống (BC KTKT trang 68) → tạm căn trái lúc đo
  const loose: [HTMLElement, string][] = [];
  for (const g of groups.values()) {
    if (g.blk.classList.contains('toc-row') || getComputedStyle(g.blk).textAlign !== 'justify') continue;
    rg.selectNodeContents(g.blk); rg.setEndBefore(g.tabs[g.tabs.length - 1]);
    if (rg.toString().split(' ').length > 5) loose.push([g.blk, g.blk.style.textAlign]);
  }
  loose.forEach(([b]) => { b.style.textAlign = 'left'; });
  const maxN = Math.max(...Array.from(groups.values()).map((g) => g.tabs.length));
  const forced = new Set<HTMLElement>(); // tab đã thử đẩy xuống dòng (mỗi tab một lần)
  const measure = (g: G, r: number): [HTMLElement, number, string, boolean] | null => {
    const t = g.tabs[r]; if (!t) return null;
    const tr = t.getBoundingClientRect();
    const x = (tr.left - g.ref) / z;
    // Word dừng ở điểm dừng đầu tiên nằm SAU chữ, dù chỉ hở rất ít ("14.1." cỡ 14 rộng 28 pt, điểm dừng 28,35 pt trong mục lục).
    // Số đo màn hình bị làm tròn theo từng chữ và theo cỡ phóng, nên khi có điểm dừng sát vị trí chữ thì so bằng bề rộng đúng theo phông
    let at = x;
    const near = (p: number) => Math.abs(p - x) < 0.8;
    if (g.stops.some((s) => near(s.pos)) || (g.hang >= 0 && near(g.hang))) { const e = exactTabX(g, r, z); if (e !== null && Math.abs(e - x) < 0.8) at = e; }
    const past = (p: number) => p > at + (p > g.right - 1 ? TAB_EPS_EDGE : TAB_EPS);
    let st: Stop | undefined = g.stops.find((s) => past(s.pos));
    if (g.hang >= 0 && past(g.hang) && (!st || g.hang < st.pos)) st = { pos: g.hang, align: 'left', leader: 'none' };
    const dflt = !st; // hết điểm dừng riêng: điểm dừng mặc định kế tiếp
    if (!st) { const last = g.stops.length ? g.stops[g.stops.length - 1].pos : 0; st = { pos: (Math.floor((Math.max(x, last) + 0.08) / dtab) + 1) * dtab, align: 'left', leader: 'none' }; }
    // chữ sau tab (tới tab kế): phần nằm cùng dòng với tab, và bề rộng phần đã rơi xuống dòng dưới
    const nx = g.tabs[r + 1];
    rg.setStartAfter(t);
    if (nx) rg.setEndBefore(nx); else rg.setEnd(g.blk, g.blk.childNodes.length);
    let right = tr.right, here = false, lt = NaN, ll = 0, lr = 0;
    for (const q of Array.from(rg.getClientRects())) {
      if (q.width < 0.5) continue;
      if (Math.abs(q.top - tr.top) < tr.height + 2 && q.bottom > tr.top && q.top < tr.bottom) { right = Math.max(right, q.right); here = true; }
      else if (q.top >= tr.bottom - 2 && (Number.isNaN(lt) || Math.abs(q.top - lt) < 3)) { if (Number.isNaN(lt)) { lt = q.top; ll = q.left; lr = q.right; } else { ll = Math.min(ll, q.left); lr = Math.max(lr, q.right); } }
    }
    // Word đưa dấu tab xuống dòng sau rồi tính điểm dừng từ đầu dòng đó khi: (a) hết điểm dừng riêng mà điểm dừng mặc định kế nằm ngoài lề
    // phải; (b) chữ sau tab căn phải không còn chỗ trên dòng. Mục lục: đề mục vừa kín dòng → dấu chấm dẫn + số trang nằm dòng dưới.
    // Ép xuống dòng bằng bề rộng tạm lớn hơn chỗ còn lại của dòng (chỗ còn lại < bề rộng chữ sau tab, vì chữ ấy đã không vừa)
    const mid = tr.left - g.blk.getBoundingClientRect().left > 8 * z;
    if (!forced.has(t) && mid && ((dflt && st.pos > g.right + 0.05) || (st.align !== 'left' && !here && !Number.isNaN(lt)))) {
      forced.add(t);
      return [t, Number.isNaN(lt) ? g.right - x + 2 : (lr - ll) / z + 1, 'none', true];
    }
    let width = st.pos - x;
    if (st.align !== 'left') {
      const seg = (right - tr.right) / z;
      width -= st.align === 'center' ? seg / 2 : seg;
      width = Math.floor(width * 64 - 1) / 64; // không để làm tròn đẩy chữ sau tab xuống dòng
    }
    return [t, Math.max(0, width), st.leader, false];
  };
  const put = (w: [HTMLElement, number, string, boolean][]) => { for (const [t, width, leader] of w) { t.style.width = width.toFixed(3) + 'px'; const cls = 'tabst ' + (t.classList.contains('toc-d') ? 'toc-d ' : '') + (leader || 'none'); if (t.className !== cls) t.className = cls; } };
  for (let r = 0; r < maxN; r++) {
    const w: [HTMLElement, number, string, boolean][] = [], gs: G[] = [];
    for (const g of groups.values()) { const m = measure(g, r); if (m) { w.push(m); gs.push(g); } }
    put(w);
    // dấu tab vừa bị đẩy xuống dòng: đo lại ở vị trí mới (đầu dòng sau)
    const again: [HTMLElement, number, string, boolean][] = [];
    w.forEach((m, i) => {
      if (!m[3]) return;
      const m2 = measure({ ...gs[i], hang: -1 }, r);
      again.push(m2 && !m2[3] ? m2 : [m[0], 0, 'none', false]); // không xuống dòng được: bỏ bề rộng tab
    });
    put(again);
  }
  loose.forEach(([b, v]) => { b.style.textAlign = v; if (!b.getAttribute('style')) b.removeAttribute('style'); });
}
/** Word 2013+ (chế độ tương thích 15): dòng căn đều hai bên được CO khoảng trắng tới 25 % để giữ thêm chữ trên dòng. Trình duyệt chỉ giãn,
    không co → đoạn căn đều mang data-jw; chữ xuống dòng ở khoảng cách tự nhiên, rồi fixJustify kéo chữ lên và co đúng những dòng Word co.
    --jws trên .doc chỉ còn là cờ bật/tắt (tệp chế độ cũ hơn 15 thì không co). */
export function markJustify(ed: HTMLElement, roots?: HTMLElement[] | null) {
  const on = !!getComputedStyle(ed).getPropertyValue('--jws').trim();
  // đọc hết rồi mới ghi: đọc, ghi xen kẽ thì mỗi đoạn trình duyệt tính lại kiểu một lần (Ctrl+A rồi Căn giữa ở tệp 176 trang: 8 giây)
  const flip = within(ed, roots, 'p, li, h1, h2, h3, h4, h5, h6, blockquote').filter((el) => (on && getComputedStyle(el).textAlign === 'justify') !== el.hasAttribute('data-jw'));
  flip.forEach((el) => { if (el.toggleAttribute('data-jw')) return; jbSig.delete(el); unwrapJbk(el); });
  // Dòng mục lục: Word không co/giãn chữ đứng trước dấu tab → chỉ co khi CHỮ của mục tự nó dài quá một dòng (đo ở khoảng cách chữ
  // tự nhiên, dấu dẫn rộng 0). Mục vừa kín một dòng, số trang không còn chỗ: chữ giữ nguyên, dấu dẫn + số trang xuống dòng dưới
  const rows = within(ed, roots, '.toc-row');
  if (!rows.length) return;
  // Chỉ đo lại dòng đã đổi (chữ, bề rộng, phông): đo một dòng phải tắt co chữ (lớp jw-off trên KHỐI MỤC LỤC – đặt trên cả vùng soạn
  // thảo thì trình duyệt tính lại kiểu của mọi đoạn trong tài liệu, 2 × 80 ms mỗi phím gõ ở tài liệu 130 trang)
  const need: HTMLElement[] = [];
  for (const r of rows) {
    const cs = getComputedStyle(r);
    if (!on || cs.textAlign !== 'justify') { TOC_JW.delete(r); continue; }
    const sg = `${r.textContent}\u0001${cs.width}|${cs.fontSize}|${cs.fontFamily}|${cs.fontWeight}|${cs.fontStyle}|${cs.paddingLeft}|${cs.paddingRight}|${cs.textIndent}|${cs.letterSpacing}|${Array.from(r.querySelectorAll<HTMLElement>('.toc-t .tabst'), (t) => t.style.width)}`; // tab sau số mục cũng chiếm chỗ của dòng
    const c = TOC_JW.get(r);
    if (!c || c.sg !== sg) { TOC_JW.set(r, { sg, multi: false }); need.push(r); }
  }
  if (need.length) {
    const hosts = new Set<HTMLElement>();
    for (const r of need) { const h = r.closest<HTMLElement>('.toc') ?? r.parentElement; if (h && !h.classList.contains('jw-off')) hosts.add(h); }
    hosts.forEach((h) => h.classList.add('jw-off'));
    for (const r of need) r.querySelectorAll<HTMLElement>('.tabst.toc-d').forEach((t) => { if (t.style.width !== '0px') t.style.width = '0px'; });
    for (const r of need) { const t = r.querySelector('.toc-t'); const rs = t ? Array.from(t.getClientRects()) : []; TOC_JW.get(r)!.multi = rs.length > 1 && rs[rs.length - 1].top > rs[0].top + rs[0].height / 2; }
    hosts.forEach((h) => h.classList.remove('jw-off'));
  }
  for (const r of rows) { const j = !!TOC_JW.get(r)?.multi; if (j !== r.hasAttribute('data-jw')) { r.toggleAttribute('data-jw', j); if (!j) { jbSig.delete(r); unwrapJbk(r); } } }
}
/** dòng mục lục căn đều: chữ của mục có dài quá một dòng không (đo ở khoảng cách chữ tự nhiên) – nhớ theo nội dung/bề rộng/phông của dòng */
const TOC_JW = new WeakMap<HTMLElement, { sg: string; multi: boolean }>();
/* Word 2013+ chọn giữa hai cách xếp chữ cuối dòng căn đều: GIỮ chữ lại (co các khoảng trắng của dòng) hoặc ĐƯA chữ xuống (giãn các khoảng
   trắng còn lại). Đo trên PDF Word của 15 tệp: chữ được giữ khi mức CO mỗi khoảng trắng không quá MỘT NỬA mức GIÃN mỗi khoảng trắng nếu đưa
   chữ xuống – tràn/n ≤ 0,5 × (rộng chữ + dấu cách − tràn)/(n − 1), n = số khoảng trắng của dòng khi giữ chữ – VÀ tổng phần co không quá 25 %
   tổng bề rộng khoảng trắng. Hơn 60 dòng có tỉ số 0,500–0,520 đều không giữ (trừ một dòng 0,503), các dòng 0,497–0,4999 đều giữ; vì vậy dòng
   sát ngưỡng phải xét bằng bề rộng chữ đúng theo phông (exactWord) và bề rộng ô đúng theo tệp (cellSlack), không dùng số đo màn hình.
   Dòng cuối đoạn không bao giờ co. Tệp ghi w:useFELayout: chữ kết thúc bằng dấu phẩy/dấu chấm ở đoạn NGOÀI bảng có ngưỡng 0,62 thay cho 0,5
   (dấu câu treo của bố cục Đông Á) – biến --jfe.
   Khúc phải co được bọc trong span.jbk có word-spacing âm. span.jbk chỉ để hiển thị: bỏ khi lưu, khi chụp Hoàn tác, dựng lại sau mỗi lần sửa.
   JB_BODY/JB_CELL: phần dôi do làm tròn, chỉ dùng cho phép xét nhanh và để chữ kéo lên chắc chắn vừa dòng. */
const JB_K = 0.5004, JB_HANG = 0.62, JB_BODY = 0.08, JB_CELL = 0.15; // JB_HANG: dấu câu nhô ra lề – chữ kết thúc bằng dấu phẩy/chấm ở tệp bố cục Đông Á: Word giữ khi tỉ số ≤ 0,606, không giữ khi ≥ 0,636 (13 dòng đo được)
const jbSig = new WeakMap<HTMLElement, string>();
let jbEpoch = 0;
if (typeof document !== 'undefined' && document.fonts) document.fonts.addEventListener?.('loadingdone', () => { jbEpoch++; });
const spaceW = new Map<string, number>();
/** các thuộc tính phông của một kiểu, đọc một lần: mỗi lần đọc một thuộc tính của getComputedStyle là trình duyệt viết lại giá trị thành chữ, đoạn 30 chữ
    đọc đi đọc lại vài trăm lần (bảng 500 trang: gần một giây trên Mac). Chỉ dùng trong một lượt tính, khi kiểu của đoạn đứng yên */
type JFont = { size: number; plain: boolean; f: string; k: string; kern: string; ls: number; sp?: number };
const JFONT = new WeakMap<CSSStyleDeclaration, JFont>();
const jfontOf = (cs: CSSStyleDeclaration): JFont => {
  let v = JFONT.get(cs); if (v) return v;
  const a = `${cs.fontStyle} ${cs.fontWeight}`, fam = cs.fontFamily, size = cs.fontSize, kern = cs.fontKerning, f = `${a} 1000px ${fam}`;
  v = { size: parseFloat(size), plain: cs.textTransform === 'none' && cs.fontVariantCaps === 'normal', f, k: `${jbEpoch}|${kern}|${f}|`, kern, ls: parseFloat(cs.letterSpacing) || 0 };
  const own = `${a} ${size} ${fam}`; v.sp = spaceW.get(own) ?? spaceOf(own, v.size);
  JFONT.set(cs, v); return v;
};
const jbSpace = (cs: CSSStyleDeclaration) => jfontOf(cs).sp!;
const spaceOf = (f: string, size: number) => {
  let w = spaceW.get(f);
  if (w === undefined) { const cv = document.createElement('canvas').getContext('2d'); if (cv) { cv.font = f; w = cv.measureText(' ').width; } else w = size * 0.25; spaceW.set(f, w); }
  return w;
};
/* Bề rộng ĐÚNG của chữ theo phông (đo ở cỡ 1.000 px rồi quy về cỡ thật). Trình duyệt làm tròn từng chữ về 1/64 px: một dòng 15–20 chữ rộng dư
   0,1–0,3 px, đủ làm sai các dòng nằm sát ngưỡng giữ/đưa chữ xuống. Chỉ đo khi dòng ở sát ngưỡng. null = chữ có trình bày đặc biệt */
const exactMemo = new Map<string, number>();
let exactCv: CanvasRenderingContext2D | null = null;
const glyphMemo = new Map<string, number>();
function glyphW(f: string, g: string): number {
  const k = `${jbEpoch}|${f}|${g}`; let w = glyphMemo.get(k);
  if (w === undefined) { w = exactCv!.measureText(g).width; glyphMemo.set(k, w); }
  return w;
}
function exactRun(t: string, cs: CSSStyleDeclaration): number | null {
  const q = jfontOf(cs), { size, f } = q;
  if (!(size > 0) || !q.plain) return null;
  const k = q.k + t;
  let w = exactMemo.get(k);
  if (w === undefined) {
    exactCv ??= document.createElement('canvas').getContext('2d'); if (!exactCv) return null;
    exactCv.font = f; if ('fontKerning' in exactCv) exactCv.fontKerning = q.kern as CanvasFontKerning;
    // WebKit không cho tắt co cặp chữ (kerning) khi đo bằng canvas: cộng từng chữ cái, giữ các cụm phông ghép thành một nét (ff, fi, fl)
    if (!('fontKerning' in exactCv) && q.kern === 'none') { w = 0; for (const g of t.match(/ff?[il]|ff|[\s\S]\p{M}*/gu) ?? []) w += glyphW(f, g); w /= 1000; }
    else w = exactCv.measureText(t).width / 1000;
    if (exactMemo.size > 20000) exactMemo.clear();
    exactMemo.set(k, w);
  }
  return w * size + q.ls * t.length;
}

/** Phần co cặp chữ giữa chữ cái và dấu cách bên cạnh ("Bộ Y tế": Y với hai dấu cách) – chỉ khi bật w:kern; Word tính cả phần này khi xét dòng */
const spaceKern = (a: string, b: string, cs: CSSStyleDeclaration): number => {
  const w = (t: string) => exactRun(t, cs) ?? 0, s = w(' ');
  return w(a + ' ') - w(a) - s + (w(' ' + b) - s - w(b));
};

/** bỏ các span.jbk trong root (bản sao để lưu/hoàn tác, hoặc trước khi tính lại) */
export function unwrapJbk(root: ParentNode) {
  const pas = new Set<Node>();
  root.querySelectorAll('span.jbk').forEach((x) => { if (x.parentNode) pas.add(x.parentNode); x.replaceWith(...Array.from(x.childNodes)); });
  pas.forEach((p) => p.normalize());
}
/* Một "chữ" để xét xuống dòng = đoạn chữ giữa hai chỗ ngắt dòng được phép: dấu cách (sp = dấu cách đứng trước) hoặc ngay sau gạch nối
   trong chữ ghép như "1104-QĐ", "API-first", "2025–2030" (hy = vị trí ngay sau gạch nối; Word cũng ngắt ở đó và xét riêng phần sau) */
type JWord = { l: number; r: number; /** bề rộng tự nhiên */ w: number; t: number; b: number; sp: { node: Text; off: number } | null; hy: { node: Text; off: number } | null; cs: CSSStyleDeclaration; node: Text; off: number; len: number; ec: string; en: Text; eo: number;
  /** đứng sau ngắt dòng cứng; bề rộng dấu tab ngay trước chữ; có ảnh/hình/trường chen trong dòng ngay trước chữ */
  br: boolean; tab: number; odd: boolean;
  /** số dấu cách đứng trước chữ và tổng bề rộng tự nhiên của chúng (mỗi dấu cách theo phông, co/giãn ký tự của chính nó) */
  ns: number; sw: number };
/** được ngắt dòng giữa hai ký tự liền nhau a|b (p = ký tự trước a): sau gạch nối khi kế tiếp là chữ cái, hoặc là số mà trước gạch cũng là chữ/số
 *  ("2009-2013"; "-5" thì không); sau gạch ngang ngắn (–) khi kế tiếp là chữ hoặc số */
const jbBreak = (a: string, b: string, p = '') => (a === '-' ? /\p{L}/u.test(b) || (/\d/.test(b) && /[A-Za-z0-9]/.test(p)) : a === '\u2013' ? /[\p{L}\p{N}]/u.test(b) : false);
/** WebKit (bản Mac) nới khung của khúc chữ có dấu tiếng Việt ra số nguyên px: cộng cả dòng thừa vài px, chữ Word giữ lại bị đưa xuống dòng
    → bề rộng chữ tính theo phông, không theo khung đo được */
const ROUND_RECT = typeof navigator !== 'undefined' && /Apple/.test(navigator.vendor ?? '');
/** WebKit cắt bỏ phần lẻ của chiều cao dòng (21,93 px thành 21 px): mỗi trang dồn thêm gần hai dòng, tài liệu 150 trang hụt 5 trang so với Word
    → dàn trang ở cỡ gấp HI_ZOOM lần (CSS zoom trên .doc) rồi thu lại đúng cỡ bằng transform: phần bị cắt chỉ còn dưới 1/16 px (không lấy lớn hơn: tọa độ của WebKit hết chỗ ở khoảng 33 triệu px, mức này đủ cho 1.800 trang). Mọi số đo
    (getBoundingClientRect, offset*, getComputedStyle) vẫn ở cỡ gốc nên mã đo đạc không phải đổi */
export const HI_ZOOM = ROUND_RECT ? 16 : 1;
/** Khi khung nhìn không còn gì để cuộn (thu nhỏ tới khi mọi trang vừa màn hình), WebKit tách .doc thành lớp vẽ riêng ở cỡ gấp HI_ZOOM lần:
    hơn 5.000 mảnh ảnh, vài GB bộ nhớ, đứng hàng chục giây → khung bọc ngoài luôn là lớp vẽ (đúng cỡ màn hình), .doc vẽ vào lớp đó */
const LAYER_CSS = '@media screen { .doc-zoom, .pp-clone { will-change: transform; } }\n';
/** Ở cỡ gấp HI_ZOOM lần, viền 0,5 pt dày đúng 0,67 px; Chromium vẽ tròn thành 1 px (cao hàng bảng theo số tròn đó, đã khớp với PDF Word)
    → ép viền ghi trong tệp về cùng số px tròn. Viền nằm trong thuộc tính style nên chọn theo chữ; chỉ các cỡ có phần lẻ hay gặp */
export const hiZoomCss = HI_ZOOM === 1 ? '' : LAYER_CSS + [['0.25pt', 1], ['0.5pt', 1], ['1pt', 1]].flatMap(([w, px]) => {
  const on = (keys: string[], prop: string) => `.doc :is(td, th, p):is(${keys.flatMap((k) => (k === 'border-width' ? [`[style*="${k}:${w};"]`, `[style*="${k}: ${w};"]`] : [`[style*="${k}:${w}"]`, `[style*="${k}: ${w}"]`])).join(', ')}) { ${prop}: ${px}px !important; }`;
  return [on(['border', 'border-width'], 'border-width'), ...['top', 'right', 'bottom', 'left'].map((q) => on([`border-${q}`, `border-${q}-width`], `border-${q}-width`))];
}).join('\n');
/** Ô vừa đổi nét từng cạnh: trình duyệt gom thành "border-width: 0.5pt 3pt 1px", luật ép viền ở trên không biết số nào của cạnh nào
    → ghi rời bốn cạnh vào thuộc tính style (chỉ cần ở WebKit; cùng một ý nghĩa, đọc và lưu như cũ) */
export function splitThinBorders(root: ParentNode | null | undefined) {
  if (HI_ZOOM === 1 || !root) return;
  root.querySelectorAll<HTMLElement>('td[style*="border-width:"], th[style*="border-width:"], p[style*="border-width:"]').forEach((e) => {
    const t = e.getAttribute('style') ?? '', m = /(^|;)\s*border-width:\s*([^;]+?)\s*(?=;|$)/.exec(t), v = m?.[2].split(/\s+/) ?? []; if (!m || v.length < 2 || !v.some((x) => /^(0\.25|0\.5|1)pt$/.test(x))) return;
    const [a, b, c, d] = [v[0], v[1], v[2] ?? v[0], v[3] ?? v[1]];
    e.setAttribute('style', t.replace(m[0], `${m[1]} border-top-width: ${a}; border-right-width: ${b}; border-bottom-width: ${c}; border-left-width: ${d}`));
  });
}
/** Safari 27.2 nhân cỡ phóng HAI lần vào bề rộng ghi ở <col> khi bảng tự co cột (các đời trước nhân một lần): ở HI_ZOOM cột rộng gấp 16 lần
    nên cột hẹp bị bóp, cột rộng phình ra → đo thử một bảng, gặp lỗi thì bù lại bằng zoom trên <col> */
let colFix: string | null = null;
export function colZoomCss(): string {
  if (colFix !== null) return colFix;
  if (HI_ZOOM === 1 || typeof document === 'undefined' || !document.body) return '';
  const d = document.createElement('div');
  d.style.cssText = `position:absolute;left:0;top:0;width:4000px;visibility:hidden;contain:strict;zoom:${HI_ZOOM}`;
  d.innerHTML = '<table style="border-collapse:collapse"><colgroup><col style="width:50px"></colgroup><tr><td style="padding:0;border:0">a</td></tr></table>';
  document.body.appendChild(d);
  const td = d.querySelector('td')!, w = td.offsetWidth; d.remove();
  if (w <= 100) return (colFix = '');
  // ô nào cũng ghi bề rộng (tệp Word) thì bỏ hẳn <col>: khi chỉ bù zoom, WebKit còn trừ lề ô ở cỡ gấp nên cột vẫn hụt. Bảng cột cố định tính đúng → không đụng
  const own = ':is([style^="width:"], [style*=";width:"], [style*="; width:"])';
  const auto = '.doc table:not([style*="table-layout: fixed"], [style*="table-layout:fixed"], [data-fixed], [data-af])';
  return (colFix = `${auto} > colgroup > col { zoom: ${1 / HI_ZOOM}; }
${auto}:not(:has(> * > tr > :is(td, th):not(${own}))) > colgroup { display: none; }`);
}
/** WebKit của một số đời hệ điều hành (WebKitGTK 2.52…) tính 1lh theo chiều cao dòng đã nhân cỡ phóng khi giãn dòng ghi bằng số tuyệt đối (pt, max(…pt)): ở HI_ZOOM lớn gấp
    16 lần, đoạn giãn dòng Chính xác/Tối thiểu tụt xuống hơn 100 px, chữ rơi ra ngoài trang → đo thử, gặp lỗi thì chia lại qua biến --l1 (styles.css) */
let lhFix: string | null = null;
export function lhZoomCss(): string {
  if (lhFix !== null) return lhFix;
  if (HI_ZOOM === 1 || typeof document === 'undefined' || !document.body) return '';
  const d = document.createElement('div');
  d.style.cssText = `position:absolute;left:0;top:0;width:100px;visibility:hidden;contain:strict;zoom:${HI_ZOOM}`;
  d.innerHTML = '<div style="font-size:16px;line-height:24px;height:1lh"></div><div style="font-size:16px;line-height:max(24px, 1em);height:1lh"></div>';
  document.body.appendChild(d);
  const bad = Array.from(d.children).map((e) => parseFloat(getComputedStyle(e).height) > 48); d.remove();
  return (lhFix = lhCssFor(bad[0], bad[1]));
}
export const lhCssFor = (x: boolean, a: boolean) => { const on = [x && '[data-lr="x"]', a && '[data-lr="a"]'].filter(Boolean).join(', '), B = '.doc .ed :is(p, h1, h2, h3, h4, h5, h6, li)', one = `calc(1lh / ${HI_ZOOM})`;
  return !on ? '' : `${B} { --l1: 1lh; }\n${B}:is(${on}) { --l1: ${one}; }\n.doc .hf .slot .hl:not(:empty) { min-height: 0; }\n.doc .hf .slot .hl:empty[style*="line-height"]:not([style*="--lhf"]) { min-height: ${one}; }`; };
/** phần dư (px) để chữ được giữ chắc chắn vừa dòng. WebKit xếp mỗi khúc định dạng rộng hơn tổng theo phông một chút nên cần dư nhiều hơn;
    dòng căn đều lại giãn ra đủ bề rộng nên không thấy khác */
const FIT_ROOM = ROUND_RECT ? 1.6 : 0.1;
/** Khung của khúc chữ, bỏ khung rỗng WebKit thêm ở cuối dòng TRÊN khi khúc chữ đứng đầu dòng (để nguyên thì chữ đầu dòng bị coi là chữ gãy
    qua hai dòng, cả đoạn không được co khoảng trắng: bản Mac xuống dòng sớm hơn Word và bản Windows một chữ) */
function inkRects(r: Range): ArrayLike<DOMRect> {
  const q = r.getClientRects(); if (q.length < 2 || q[0].width > 0) return q;
  const a = Array.from(q), b = a.filter((x) => x.width > 0);
  return b.length ? b : a.slice(-1);
}
function jbWords(el: HTMLElement, zm: number): JWord[] | null {
  const out: JWord[] = [];
  const LOOK = 'br, .tabst, img, .kobj, .eq, .shape, .chart';
  const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, { acceptNode: (n) => {
    if (n.nodeType === 1) {
      const e = n as HTMLElement;
      if (e.matches(LOOK)) return NodeFilter.FILTER_ACCEPT;
      return e !== el && (e.matches('p, li, h1, h2, h3, h4, h5, h6, table, blockquote, .fn-ref') || e.contentEditable === 'false') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_SKIP;
    }
    return n.parentElement!.closest(LOOK) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT; } });
  let br = false, tab = 0, odd = false, ns = 0, sw = 0; // ns, sw: các dấu cách từ chữ trước tới đây
  let lastSp: { node: Text; off: number } | null = null, prevSpace = true, cur: JWord | null = null;
  const rg = rng(5);
  for (let n = tw.nextNode(); n; n = tw.nextNode()) {
    if (n.nodeType === 1) {
      const e = n as HTMLElement;
      if (e.tagName === 'BR') { br = true; prevSpace = true; cur = null; continue; }
      const f = getComputedStyle(e); if (f.position === 'absolute' || f.float !== 'none' || f.display === 'none') continue;
      if (e.classList.contains('tabst')) { tab += e.getBoundingClientRect().width; prevSpace = true; cur = null; } else odd = true;
      continue;
    }
    const t = n as Text, s = t.data;
    if (!s) continue;
    const cs = getComputedStyle(t.parentElement!);
    const fnl = t.parentElement!.closest<HTMLElement>('sup.fnref[data-fl]');
    if (t.parentElement!.classList.contains('jb0')) { const c0 = getComputedStyle(t.parentElement!.parentElement!); ns += s.length; sw += s.length * (jbSpace(c0) + jfontOf(c0).ls) * zm; continue; } // dấu cách thừa đang ẩn ở đầu dòng
    const sp1 = (jbSpace(cs) + jfontOf(cs).ls) * zm; // co/giãn ký tự áp cả cho dấu cách như Word
    const pre = cs.whiteSpace.startsWith('pre'), re = pre ? /\n|[^ \n]+| +/g : /[^ ]+| +/g; let m: RegExpExecArray | null; // chú thích giữ dấu xuống dòng trong chữ
    while ((m = re.exec(s))) {
      if (m[0] === '\n') { br = true; prevSpace = true; cur = null; continue; }
      if (m[0][0] === ' ') { lastSp = { node: t, off: m.index + m[0].length - 1 }; prevSpace = true; cur = null; ns++; sw += sp1; continue; } // dấu cách thường liền nhau: trình duyệt gộp làm một
      const w = m[0];
      for (let k = 1, st = 0; k <= w.length; k++) {
        if (k < w.length && !jbBreak(w[k - 1], w[k], w[k - 2])) continue;
        const st0 = st, from = m.index + st, len = k - st; st = k;
        rg.setStart(t, from); rg.setEnd(t, from + len);
        // số tham chiếu chú thích hiện theo trang (data-fl): chữ gốc cỡ 0, số hiện là ::after → lấy khung của thẻ sup (gồm cả ::after);
        // khung cỡ 0 của chữ gốc nằm lệch dòng làm "tư¹" bị coi là sang dòng khác và dòng bị ngắt sớm (E-HSMT trang 31)
        // (khung của sup cỡ 0 không có chiều cao: lấy đỉnh/đáy theo chữ đứng liền trước nó)
        const fb = fnl ? fnl.getBoundingClientRect() : null;
        const pw: JWord | null = cur;
        const fl: { left: number; right: number; top: number; bottom: number }[] | null = fb ? [{ left: fb.left, right: fb.right, top: pw && !prevSpace ? pw.t : fb.top - 10, bottom: pw && !prevSpace ? pw.b : fb.top + 6 }] : null;
        const rs: ArrayLike<{ left: number; right: number; top: number; bottom: number }> = fl ?? inkRects(rg); if (!rs.length) continue;
        const a = rs[0], z = rs[rs.length - 1];
        if (rs.length > 1 && Math.abs(z.top - a.top) > 2) return null; // chữ dài tự gãy giữa chữ – bỏ qua đoạn
        const c: JWord | null = cur;
        // dấu cách không ngắt (U+00A0) trong chữ: trình duyệt giãn nó khi căn đều, Word thì không → tính theo bề rộng tự nhiên
        let w0 = z.right - a.left;
        const xw = ROUND_RECT && !fl ? exactRun(w.slice(st0, k), cs) : null;
        if (xw !== null && Math.abs(xw * zm - w0) < 3) w0 = xw * zm;
        else if (!fl) for (let q = s.indexOf('\u00a0', from); q >= 0 && q < from + len; q = s.indexOf('\u00a0', q + 1)) {
          rg.setStart(t, q); rg.setEnd(t, q + 1);
          w0 += sp1 - rg.getBoundingClientRect().width;
        }
        // nối vào chữ đang dở (chữ bị tách nhiều run) – trừ khi chỗ nối là chỗ ngắt sau gạch nối hoặc phần này đã nằm ở dòng khác
        if (!prevSpace && c && from === m.index && !jbBreak(c.ec, w[0]) && Math.abs(a.top - c.t) < (c.b - c.t) / 2) { c.w += w0; c.r = Math.max(c.r, z.right); c.l = Math.min(c.l, a.left); c.ec = w[k - 1]; c.en = t; c.eo = from + len; continue; }
        const afterSp: boolean = prevSpace || !c;
        // hai dấu cách liền nhau của tệp Word được đọc thành " " + U+00A0: vẫn là dấu cách co giãn được, không thuộc bề rộng chữ
        if (afterSp && ns) for (let q = from; q < from + len - 1 && s[q] === '\u00a0'; q++) { ns++; sw += sp1; w0 -= sp1; }
        if (afterSp && ns === 1 && out.length && jfontOf(cs).kern !== 'none') sw += spaceKern(out[out.length - 1].ec, w[0], cs) * zm;
        cur = { l: a.left, r: z.right, w: w0, t: a.top, b: a.bottom, sp: afterSp ? lastSp : null, hy: afterSp ? null : { node: t, off: from }, cs, node: t, off: from, len, ec: w[k - 1], en: t, eo: from + len, br, tab, odd, ns, sw };
        br = false; tab = 0; odd = false; ns = 0; sw = 0;
        out.push(cur); prevSpace = false;
      }
    }
  }
  if (ROUND_RECT && out.length) { // mép trái chữ đầu dòng cũng bị làm tròn xuống: lấy lại mép thật của vùng chữ, dòng đầu cộng thụt đầu dòng
    const c = getComputedStyle(el), b = el.getBoundingClientRect().left + ((parseFloat(c.paddingLeft) || 0) + (parseFloat(c.borderLeftWidth) || 0)) * zm, b1 = b + (parseFloat(c.textIndent) || 0) * zm;
    for (const q of out) for (const x of q === out[0] ? [b1, b] : [b]) if (x > q.l && x - q.l < 1.01 * Math.max(1, zm)) { q.l = x; break; }
  }
  return out;
}
/** bề rộng đúng của một chữ (px bố cục), chữ có thể nằm trên nhiều nút chữ khác định dạng; không tính được thì trả bề rộng đo trên màn hình */
function exactWord(q: JWord, z: number): number {
  let sum = 0;
  const tw = document.createTreeWalker(q.node.getRootNode(), NodeFilter.SHOW_TEXT); tw.currentNode = q.node;
  for (let n: Node | null = q.node; n; n = tw.nextNode()) {
    const t = n as Text, pa = t.parentElement!;
    let s = t.data.slice(t === q.node ? q.off : 0, t === q.en ? q.eo : undefined);
    if (t === q.node && q.sp) s = s.replace(/^\u00a0+(?=.)/, ''); // dấu cách thứ hai trở đi: đã tính vào khoảng trắng
    if (pa.closest('sup.fnref[data-fl]')) return q.w / z;
    const w = s ? exactRun(s, t === q.node ? q.cs : getComputedStyle(pa)) : 0;
    if (w === null) return q.w / z;
    sum += w;
    if (t === q.en) break;
  }
  return Math.abs(sum - q.w / z) > 1 ? q.w / z : sum; // lệch nhiều: có phần trình bày không tính tới
}
/** Con trực tiếp theo tên thẻ. Không dùng querySelectorAll(':scope > …'): trình duyệt dò cả tài liệu cho mỗi bảng, 3.000 bảng mất nửa giây */
const kidsOf = (l: Element[], tag: string): HTMLElement[] => l.flatMap((e) => Array.from(e.children).filter((c) => c.tagName === tag)) as HTMLElement[];
/** Phần chênh giữa bề rộng vùng chữ của ô theo Word (bề rộng cột trong tệp trừ lề ô) và bề rộng trình duyệt chia được – viền gộp và làm tròn
    cột làm ô hẹp hơn 0,2–1,6 px. Chỉ dùng để XÉT giữ hay đưa chữ xuống; chữ vẫn xếp trong ô đang vẽ */
type SlackMemo = Map<Element, number> & { cols?: Map<Element, number[]> };
function cellSlack(el: HTMLElement, z: number, memo: SlackMemo): number {
  const td = el.closest<HTMLTableCellElement>('td, th'); if (!td) return 0;
  const had = memo.get(td); if (had !== undefined) return had;
  let out = 0;
  const tb = td.closest('table')!; let cols = memo.cols?.get(tb); // cột của bảng: đọc một lần cho cả bảng (bảng trăm trang có hàng nghìn ô)
  if (!cols) { cols = kidsOf(kidsOf([tb], 'COLGROUP'), 'COL').map((c) => (/pt$/.test(c.style.width) ? parseFloat(c.style.width) / 0.75 : NaN)); (memo.cols ??= new Map()).set(tb, cols); }
  const cm = tb.dataset.cm?.split(',').map(Number), cs = getComputedStyle(td), inl = td.style.padding && /pt/.test(td.style.padding);
  if (cols.length && !cols.some(isNaN) && cm?.length === 4) {
    // viền gộp: getComputedStyle báo 0 px ở cạnh do ô bên cạnh vẽ, nên lấy bề rộng thật từ chính đoạn nằm ngay trong ô
    const bw = td.getBoundingClientRect().width / z, ec = getComputedStyle(el);
    const room = el.parentElement === td ? el.getBoundingClientRect().width / z + (parseFloat(ec.marginLeft) || 0) + (parseFloat(ec.marginRight) || 0)
      : bw - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0) - Math.max(parseFloat(cs.borderLeftWidth) || 0, parseFloat(cs.borderRightWidth) || 0);
    let col: number | null = null;
    // các cột hơn kém nhau dưới 0,3 px (làm tròn trong tệp): chọn theo bề rộng ghi ở chính ô, không theo số đo trên màn hình (BC KTKT trang 26)
    const own = /pt$/.test(td.style.width) ? parseFloat(td.style.width) / 0.75 : NaN, far = (w: number) => { const d = Math.abs(w - bw); return d < 0.3 && !isNaN(own) ? Math.min(0.3, Math.abs(w - own)) : d; };
    for (let i = 0; i + td.colSpan <= cols.length; i++) { const w = cols!.slice(i, i + td.colSpan).reduce((a, b) => a + b, 0); if (col === null || far(w) < far(col)) col = w; }
    // lề ô bằng 0 mà có viền: Word chừa nửa bề dày viền mỗi bên cho chữ khỏi đè lên viền
    const pad = (own: string, tw: number, bd: string) => Math.max(inl ? parseFloat(own) || 0 : tw / 15, (parseFloat(bd) || 0) / 2);
    const pads = pad(cs.paddingLeft, cm[3], cs.borderLeftWidth) + pad(cs.paddingRight, cm[1], cs.borderRightWidth);
    if (col !== null) { const d = col - pads - room; if (Math.abs(d) < 2) out = d; } // âm: ô không viền, trình duyệt cho rộng hơn Word đúng một nét viền
  }
  memo.set(td, out);
  return out;
}
/** Dòng gồm các chữ at…i: kéo được thêm chữ nào của dòng dưới lên bằng cách co khoảng trắng như Word (xét từ chữ xa nhất).
    from/to: khúc phải co; ws: word-spacing (px bố cục); ls: letter-spacing của dấu câu treo (null = không treo) */
function pullUp(ws: JWord[], at: number, i: number, avail: number, z: number, hangP: boolean, slack = 0): { from: number; to: number; ws: number; ls: number | null } | null {
  const inCell = !!ws[at].node.parentElement!.closest('td,th'), dl = (inCell ? JB_CELL : JB_BODY) * z;
  let sum = 0, n = 0, sn = 0, k0 = at; // n, sn: số và tổng bề rộng tự nhiên các khoảng trắng co được
  for (let k = at; k <= i; k++) {
    const q = ws[k];
    if (k > at) { if (q.odd) return null; sum += q.sw; if (q.tab) { sum += q.tab; k0 = k; n = 0; sn = 0; } else { n += q.ns; sn += q.sw; } } // có dấu tab: chỉ khoảng trắng sau dấu tab cuối co được
    sum += q.w;
  }
  let best: { from: number; to: number; ws: number; ls: number | null } | null = null;
  for (let j = i + 1; j < ws.length && j <= i + 6; j++) {
    const X = ws[j];
    if (X.br || X.odd || X.tab || (!X.sp && !X.hy)) break;
    sum += X.w + X.sw; n += X.ns; sn += X.sw;
    const S = sn / Math.max(1, n), w = X.w;
    if (!n || S <= 0) continue;
    const ov0 = sum - avail - dl, ov = Math.max(0, ov0), eps = (FIT_ROOM + 0.03 * n) * z, capTol = inCell ? 0.11 * z : 0.005 * n; // eps: khung từng chữ làm tròn 1/64 px
    if (ov0 + dl < -0.03 * n * z) continue; // trình duyệt không xếp vừa vì lý do khác
    if (ov / n > S + 2 * z / n) break;
    // đưa chữ xuống thì dòng thiếu: bề rộng chữ (+ dấu cách trước nó) − phần tràn, chia cho các khoảng trắng còn lại
    const give = (w + X.sw - ov) / Math.max(1, n - X.ns), punct = hangP && (X.ec === ',' || X.ec === '.');
    let keep = ov0 + dl <= 0.25 * sn + capTol && ov / n <= (punct ? JB_HANG : JB_K) * give;
    const m = Math.min(0.25 * sn - ov0 - dl, (punct ? JB_HANG : JB_K) * give * n - ov) / z;
    if (m > -1.2 - slack && m < 0.8) { // sát ngưỡng: xét lại bằng bề rộng đúng
      const c0 = ws[at].cs, s1 = exactRun(' ', c0), fs = (s1 ? s1 / (jbSpace(c0) + jfontOf(c0).ls) : 1) / z;
      let e = -avail / z - slack, wl = 0, es = 0;
      for (let k = at; k <= j; k++) { wl = exactWord(ws[k], z); e += wl; if (k > at) { e += ws[k].sw * fs; if (k > k0) es += ws[k].sw * fs; } }
      if (k0 > at) for (let k = at + 1; k <= k0; k++) e += ws[k].tab / z;
      const E = Math.max(0, e), sE = es / n, gE = (wl + X.sw * fs - E) / Math.max(1, n - X.ns);
      keep = E <= 0.25 * es && E / n <= (punct ? JB_HANG : JB_K) * gE;
    }
    if (keep) { best = { from: k0, to: j, ws: -(ov + dl + eps) / n / z, ls: null }; continue; }
    /* dấu câu treo: chữ kết thúc bằng dấu phẩy/dấu chấm, co hết 25 % vẫn thiếu chỗ nhưng thiếu không quá bề rộng của chính dấu đó → Word
       vẫn giữ chữ trên dòng, dấu câu nhô ra ngoài lề phải (Tập 1, 2, 8: nhô đúng 4,3–4,4 px = một dấu cỡ 13) – dấu nằm trong span.jbp rộng 0 */
    if (punct && X.sp && X.eo > 0 && ov - n * 0.25 * S < S && ov / n <= JB_HANG * give) {
      const r = rng(7); r.setStart(X.en, X.eo - 1); r.setEnd(X.en, X.eo); const pw = r.getBoundingClientRect().width;
      if (ov - pw <= n * 0.25 * S) best = { from: k0, to: j, ws: -(Math.max(0, ov - pw) + dl + eps) / n / z, ls: -pw / z + (parseFloat(X.cs.letterSpacing) || 0) };
    }
  }
  return best;
}
/** bọc các nút chữ từ chữ A tới hết chữ X trong span.jbk có word-spacing đã cho; ls: thêm span.jbp cho ký tự cuối */
function shrinkLine(el: HTMLElement, A: JWord, X: JWord, wsp: number, ls: number | null): HTMLElement[] {
  const parts: [Text, number, number, boolean][] = [];
  const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); tw.currentNode = A.node;
  for (let n: Node | null = A.node; n; n = tw.nextNode()) {
    const t = n as Text, a = t === A.node ? A.off : 0, b = t === X.en ? X.eo : t.data.length;
    const lock = t.parentElement!.closest('[contenteditable="false"]'); // phần khóa nằm trong dòng (trường, dấu tab); cả khối khóa (mục lục) thì vẫn co
    if (b > a && !(lock && lock !== el && el.contains(lock))) { if (t === X.en && ls !== null) { if (b - 1 > a) parts.push([t, a, b - 1, false]); parts.push([t, b - 1, b, true]); } else parts.push([t, a, b, false]); }
    if (t === X.en) break;
  }
  const made: HTMLElement[] = [], r = rng(7);
  for (const [t, a, b, hang] of parts.reverse()) { // từ cuối lên: các vị trí phía trước trong cùng nút chữ không đổi
    const sp = document.createElement('span'); sp.className = hang ? 'jbk jbp' : 'jbk';
    if (hang) sp.style.letterSpacing = ls!.toFixed(3) + 'px'; else sp.style.wordSpacing = wsp.toFixed(3) + 'px';
    r.setStart(t, a); r.setEnd(t, b); r.surroundContents(sp); made.unshift(sp);
  }
  return made;
}
const NESTED = 'ul, ol, table, p, blockquote';
/** chú thích cuối trang căn đều: áp cùng luật co chữ như thân bài (chú thích đang được sửa thì để yên) */
export function justifyNotes(root: ParentNode) {
  fixJustify(Array.from(root.querySelectorAll<HTMLElement>('.fn-note')).filter((el) => {
    const cs = getComputedStyle(el);
    return cs.textAlign === 'justify' && !!cs.getPropertyValue('--jws').trim() && !el.contains(document.activeElement);
  }));
}
type JSeg = { from: number; to: number; ws: number; ls: number | null };
/** Các khúc phải co của cả đoạn, tính từ bề rộng từng chữ trong MỘT lần đo. starts: chữ đầu mỗi dòng sau khi co.
    null: đoạn không tính trước được (có dấu tab/hình trong dòng, dòng hẹp lại vì ảnh nổi) → fixSlow đo lại sau từng dòng */
function planJustify(ws: JWord[], right: number, z: number, hangP: boolean, slack: number): { segs: JSeg[]; starts: number[] } | null {
  const ls = [0]; for (let i = 1; i < ws.length; i++) if (ws[i].t >= ws[i - 1].t + (ws[i - 1].b - ws[i - 1].t) / 2) ls.push(i);
  if (ls.length < 2) return { segs: [], starts: ls };
  const left = ws[ls[1]].l, segs: JSeg[] = [], starts = [0]; let at = 0, moved = false;
  while (at < ws.length) {
    let i = at;
    if (!moved) i = (ls[ls.indexOf(at) + 1] ?? ws.length) - 1; // chưa co dòng nào: chỗ xuống dòng đang có là thật
    else {
      let sum = ws[at].w; const av = right - left + 0.01 * z;
      while (i + 1 < ws.length && !ws[i + 1].br && (sum += ws[i + 1].sw + ws[i + 1].w) <= av) i++;
    }
    if (i >= ws.length - 1) break;
    const hit = pullUp(ws, at, i, right - (at ? (moved ? left : ws[at].l) : ws[0].l), z, hangP, slack);
    if (hit) {
      if (!moved && (ws.some((q, k) => k > at && (q.tab || q.odd)) || ls.some((k, n) => n > 0 && Math.abs(ws[k].l - left) > 0.5 * z))) return null;
      segs.push(hit); moved = true; i = hit.to;
    }
    at = i + 1; if (at < ws.length) starts.push(at);
  }
  return { segs, starts };
}
/** Đoạn không co khoảng trắng (căn trái/giữa/phải, tệp chế độ cũ): Word xếp chữ theo bề rộng đúng của phông. Trình duyệt làm tròn cỡ chữ
    (11 pt hẹp hơn 0,07 %) và viền ô làm vùng chữ hẹp hơn, nên dòng vừa khít bị giữ thừa hoặc thiếu một chữ. Chỉ xét dòng còn/thiếu dưới
    NAT_EDGE px: brks = chữ phải đưa xuống dòng, segs = khúc phải ép lại một chút để giữ chữ. null: có hình giữa đoạn, hoặc tab ở đoạn không căn trái */
const NAT_EDGE = 1.2;
function planNatural(ws: JWord[], el: HTMLElement, cs: CSSStyleDeclaration, z: number, slack: number): { segs: JSeg[]; brks: number[]; starts: number[] } | null {
  if (ws.some((q) => q.odd)) return null;
  // dấu tab giữa dòng ("4.<tab>Hành vi bị cấm"): chỉ xét đoạn căn trái với điểm dừng trái – chữ sau tab bắt đầu đúng ở điểm dừng (vị trí đo được)
  const tabbed = ws.some((q, k) => k > 0 && q.tab);
  if (tabbed && (!/^(left|start|-webkit-auto)$/.test(cs.textAlign) || /"align":"(?!left)/.test(el.dataset.tabs ?? ''))) return null;
  const sameLine = (a: JWord, b: JWord) => Math.abs(a.t - b.t) < (a.b - a.t) / 2;
  const box = el.getBoundingClientRect(), f = (v: string) => (parseFloat(v) || 0) * z;
  const L = box.left + f(cs.paddingLeft) + f(cs.borderLeftWidth), right = box.right - f(cs.paddingRight) - f(cs.borderRightWidth);
  const own = cs.textAlign === 'left' || cs.textAlign === 'start' || cs.textAlign === 'justify' || cs.textAlign === '-webkit-auto';
  // số tự động đứng trước chữ ("Bảng 11:") ở đoạn căn giữa: suy bề rộng số từ dòng đầu đang nằm giữa vùng chữ
  let num = 0;
  if (!own && !['none', 'normal'].includes(getComputedStyle(el, '::before').content)) {
    if (cs.textAlign !== 'center') return null;
    let e = 0; while (e + 1 < ws.length && ws[e + 1].t < ws[0].t + (ws[0].b - ws[0].t) / 2) e++;
    num = cs.getPropertyValue('--hnt') ? f(cs.getPropertyValue('--hnt')) : Math.max(0, ws[0].l - (L + f(cs.textIndent) + right - ws[e].r));
  }
  const segs: JSeg[] = [], brks: number[] = [], starts = [0]; let at = 0;
  // đoạn căn đều vào đây là tệp chế độ cũ (compat ≤ 14): ngoài bảng Word nới tới một twip (nửa twip đo được ở một dòng); trong ô bảng thì
  // không (bốn dòng vượt 0,015–0,048 px đều xuống dòng)
  const tol = cs.textAlign === 'justify' && !el.closest('td, th') ? 0.05 : NAT_TOL;
  const ew = (k: number) => exactWord(ws[k], z), fe = !!cs.getPropertyValue('--jfe').trim();
  while (at < ws.length) {
    const avail = right - (at ? L : own ? ws[0].l : L + f(cs.textIndent) + num);
    let sum = ws[at].w, i = at;
    const stop = (k: number) => k >= ws.length || ws[k].br;
    const tb = (k: number) => (tabbed ? ws[k].tab : 0);
    while (!stop(i + 1) && sum + ws[i + 1].sw + tb(i + 1) + ws[i + 1].w <= avail + 0.02 * z) { i++; sum += ws[i].sw + tb(i) + ws[i].w; }
    let k0 = at; if (tabbed) for (let k = at + 1; k <= i + 1 && k < ws.length; k++) if (ws[k].tab) k0 = k;
    if (k0 > at && !sameLine(ws[at], ws[k0])) return null; // chỗ xuống dòng quanh dấu tab chưa ổn định
    const c0 = ws[at].cs, s1 = exactRun(' ', c0), fs = (s1 ? s1 / (jbSpace(c0) + jfontOf(c0).ls) : 1) / z;
    const exact = (to: number) => { let e = (ws[k0].l - ws[at].l) / z; for (let k = k0; k <= to; k++) e += ew(k) + (k > k0 ? ws[k].sw * fs : 0); return e - avail / z - slack; };
    const next = stop(i + 1) ? null : ws[i + 1];
    if (i > at && ws[i].sp && avail - sum < NAT_EDGE * z && exact(i) > tol) { brks.push(i); i--; }
    else if (next?.sp && sum + next.sw + tb(i + 1) + next.w - avail < (NAT_EDGE + slack) * z && exact(i + 1) <= tol) {
      let n = 0; for (let k = k0 + 1; k <= i + 1; k++) n += ws[k].ns;
      const ov = Math.max(0, sum + next.sw + tb(i + 1) + next.w - avail); i++;
      if (n) segs.push({ from: k0, to: i, ws: -(ov + (FIT_ROOM + 0.03 * n) * z) / n / z, ls: null }); else i--;
    }
    // bố cục Đông Á: dòng không bắt đầu bằng dấu câu ("án , 02") → chữ đứng trước xuống dòng cùng dấu câu
    else if (fe && next?.sp && i > at && ws[i].sp && /^[,.;:!?)\]}]$/.test(next.node.data.slice(next.off, next.off + next.len))) { brks.push(i); i--; }
    // chữ kế tiếp tràn chút ít mà trình duyệt vẫn giữ trên dòng (tổng từng chữ lớn hơn bề rộng cả dòng do làm tròn)
    else if (next?.sp && sum + next.sw + tb(i + 1) + next.w - avail < NAT_EDGE * z && (segs.length || brks.length || next.t < ws[i].t + (ws[i].b - ws[i].t) / 2)) brks.push(i + 1);
    at = i + 1; if (at < ws.length) starts.push(at);
  }
  return { segs, brks, starts };
}
/** Word: tổng bề rộng đúng ≤ bề rộng vùng chữ thì giữ (đo 80 dòng của 6 tệp: giữ tới 0,000 px, không giữ từ 0,002 px) */
const NAT_TOL = 0.001;
/** ép xuống dòng trước chữ X: dấu cách ngay trước nó thành rất rộng (cuối dòng nên không thấy) */
function breakBefore(X: JWord) {
  const q = X.sp!, r = rng(7), sp = document.createElement('span'); sp.className = 'jbk'; sp.style.wordSpacing = '3000px';
  r.setStart(q.node, q.off); r.setEnd(q.node, q.off + 1); r.surroundContents(sp);
}
/** đo – co một dòng – đo lại, cho đoạn không tính trước được. Mọi đoạn cùng đi từng bước: một lần trình duyệt dàn lại dùng chung cho cả loạt */
function fixSlow(list: { el: HTMLElement; z: number; right: number; hangP: boolean; slack: number }[]) {
  let live = list.map((x) => ({ ...x, done: new Set<number>() })); // done: dòng (theo thứ tự chữ đầu dòng) đã xét
  for (let guard = 0; guard < 300 && live.length; guard++) {
    const words = live.map((x) => jbWords(x.el, x.z));
    const made = live.map((x, n) => {
      const ws = words[n];
      if (!ws || ws.length < 3) return null;
      for (let i = 0, ls = 0; i < ws.length - 1; i++) {
        if (ws[i + 1].t < ws[i].t + (ws[i].b - ws[i].t) / 2) continue; // còn cùng dòng
        const at = ls; ls = i + 1;
        if (x.done.has(at)) continue;
        x.done.add(at);
        const hit = pullUp(ws, at, i, x.right - ws[at].l, x.z, x.hangP, x.slack);
        if (hit) return { hit, X: ws[hit.to], from: ws[hit.from] }; // các dòng sau sẽ dời: đo lại ở lượt kế
      }
      return null;
    });
    const spans = live.map((x, n) => { const m = made[n]; return m ? shrinkLine(x.el, m.from, m.X, m.hit.ws, m.hit.ls) : []; });
    // chữ kéo lên phải thật sự nằm trên dòng này (dòng hẹp lại vì ảnh nổi, chữ dính liền phần sau…); không thì trả như cũ
    const back = live.map((x, n) => {
      const m = made[n], sp = spans[n]; if (!m) return false;
      const y0 = sp[0]?.getClientRects()[0], y1 = sp.length ? sp[sp.length - 1].getClientRects() : null;
      return !y0 || !y1?.length || Math.abs(y1[y1.length - 1].bottom - y0.bottom) > Math.max(6 * x.z, (m.X.b - m.X.t) / 2);
    });
    back.forEach((b, n) => { if (b) spans[n].forEach((m) => { const pa = m.parentNode; m.replaceWith(...Array.from(m.childNodes)); pa?.normalize(); }); });
    live = live.filter((_, n) => made[n]);
  }
}
/** Hai dấu cách liền nhau của tệp Word được đọc thành " " + U+00A0; đúng chỗ xuống dòng thì U+00A0 sang đầu dòng sau, đẩy chữ vào một dấu
    cách. Word để mọi dấu cách thừa ở cuối dòng trên → U+00A0 đứng đầu dòng nằm trong span.jbk.jb0 (rộng 0) */
function hideLeadSpace(els: HTMLElement[], redo = false) {
  if (redo) for (const el of els) el.querySelectorAll('span.jb0').forEach((q) => { q.replaceWith(...Array.from(q.childNodes)); });
  const some = els.filter((el) => / \u00a0/.test(el.textContent ?? ''));
  if (redo) some.forEach((el) => el.normalize());
  // đo hết mọi đoạn rồi mới ghi vào những đoạn có dòng bắt đầu bằng dấu cách thừa (ghi xen kẽ thì mỗi đoạn trình duyệt dàn lại cả tài liệu)
  some.filter((el) => leadSpace(el, false)).forEach((el) => leadSpace(el, true));
}
/** act = false: chỉ xem đoạn có dòng nào bắt đầu bằng dấu cách thừa không */
function leadSpace(el: HTMLElement, act: boolean): boolean {
  const r = rng(7), box = (t: Text, k: number) => { r.setStart(t, k); r.setEnd(t, k + 1); const q = r.getClientRects(); return q[q.length - 1]; };
  const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); let last: [Text, number] | null = null, blank: [Text, number] | null = null, sp = false; // last: ký tự khác dấu cách gần nhất; blank: dấu cách gần nhất
  for (let n = tw.nextNode() as Text | null; n; n = tw.nextNode() as Text | null) {
    if (n.parentElement!.closest('[contenteditable="false"], .jb0') || (el.tagName === 'LI' && n.parentElement!.closest(NESTED + ', li') !== el)) { sp = false; last = null; continue; }
    for (let k = 0; k < n.data.length; k++) {
      const ch = n.data[k];
      if (ch === ' ') { sp = !!last; blank = [n, k]; continue; }
      if (ch !== '\u00a0' || !sp || !last) { last = [n, k]; sp = false; continue; }
      let e = k; while (n.data[e] === '\u00a0') e++;
      const a = box(...last), b = box(n, k);
      if (a && b && b.top > a.top + a.height / 2) {
        if (!act) return true;
        const s = document.createElement('span'); s.className = 'jbk jb0'; r.setStart(n, k); r.setEnd(n, e); r.surroundContents(s);
        // bỏ dấu cách thừa làm chữ vừa dòng trên: Word tính cả dấu cách đó nên chữ vẫn xuống dòng → ép xuống dòng
        tw.currentNode = s.lastChild!; const nx = tw.nextNode() as Text | null, c = nx?.data ? box(nx, 0) : null;
        if (c && blank && c.top < a.top + a.height / 2) {
          const h = document.createElement('span'); h.className = 'jbk'; h.style.wordSpacing = '3000px';
          r.setStart(...blank); r.setEnd(blank[0], blank[1] + 1); r.surroundContents(h);
        }
        tw.currentNode = s.lastChild!; last = null; sp = false; break; // phần chữ còn lại là nút kế tiếp
      }
      k = e - 1; sp = false;
    }
  }
  return false;
}
/** Đoạn không co khoảng trắng cần xét chỗ xuống dòng: nhiều dòng, hoặc một dòng gần kín bề rộng */
function naturalEdge(ed: HTMLElement, roots: HTMLElement[] | null | undefined): HTMLElement[] {
  const z = zoomOf(ed), r = rng(6);
  return within(ed, roots, 'p:not([data-jw]), h1:not([data-jw]), h2:not([data-jw]), h3:not([data-jw]), h4:not([data-jw]), li:not([data-jw])').filter((el) => {
    if (el.tagName === 'LI' && el.querySelector(NESTED)) return false;
    if (el.querySelector('span.jbk') || / \u00a0/.test(el.textContent ?? '')) return true;
    const w = el.clientWidth; if (!w) return false;
    r.selectNodeContents(el); const b = r.getBoundingClientRect();
    const num = el.dataset.sn !== undefined || el.dataset.hn !== undefined ? 160 : 0; // số tự động (::before) không nằm trong vùng chữ đo được
    return b.width > 0 && w * z - b.width < (60 + num) * z; // dòng dài nhất còn cách lề dưới một chữ
  });
}
/** Đoạn nằm ngay trong ô của bảng lề ô bằng 0 (--zr trên bảng, ô không đặt lề riêng): đánh dấu data-zr cho luật CSS nới đoạn (styles.css) */
export function markRoom(ed: HTMLElement, roots?: HTMLElement[] | null) {
  const on = !!ed.querySelector('table[style*="--zr"]'); if (!on && !ed.querySelector('p[data-zr]')) return;
  const memo = new Map<Element, boolean>();
  for (const p of within(ed, roots, on ? 'td > p, th > p' : 'p[data-zr]')) {
    const c = p.parentElement!; let z = memo.get(c);
    if (z === undefined) { const t = c.parentElement?.parentElement?.parentElement; memo.set(c, (z = /^T[DH]$/.test(c.tagName) && !!t && t.tagName === 'TABLE' && c.parentElement!.parentElement!.tagName === 'TBODY' && !!t.style.getPropertyValue('--zr') && !/padding/.test(c.getAttribute('style') ?? ''))); }
    if (z !== p.hasAttribute('data-zr')) { if (z) p.setAttribute('data-zr', ''); else p.removeAttribute('data-zr'); }
  }
}
/** Bảng lề ô bằng 0 (--zr): chép thụt phải của từng đoạn sang --mr0 để luật CSS nới đoạn vẫn giữ đúng thụt phải (styles.css) */
function cellRoom(ed: HTMLElement, roots: HTMLElement[] | null | undefined) {
  if (!ed.querySelector('table[style*="--zr"]')) return;
  for (const p of within(ed, roots, 'table[style*="--zr"] p')) {
    const mr = p.style.marginRight; if (p.style.getPropertyValue('--mr0') === mr) continue;
    if (mr) p.style.setProperty('--mr0', mr); else p.style.removeProperty('--mr0');
  }
}
/** Đoạn chữ trơn trong ô bảng mà chỗ xuống dòng nào cũng rõ ràng: xếp thử bằng bề rộng chữ theo phông (nhớ sẵn theo từng chữ), mọi chỗ giữ hay đưa chữ
    xuống đều cách ngưỡng hơn CLEAR px, tức planNatural chắc chắn không phải sửa gì → khỏi đo từng chữ trên màn hình (bảng 500 trang có hơn một vạn đoạn).
    Không chắc (có thẻ định dạng, số tự động, chỗ ngắt giữa chữ, chữ dài hơn ô, hình nổi trong bảng…) thì trả false để đo như thường */
const CLEAR = 3.5; // NAT_EDGE + phần chênh bề rộng ô (cellSlack, dưới 2 px), còn lại là làm tròn
function clearLines(el: HTMLElement, cs: CSSStyleDeclaration, easy: Map<Element, boolean>, slacks: SlackMemo): boolean {
  const t = el.firstChild as Text | null;
  if (!t || t.nodeType !== 3 || t.nextSibling || el.hasAttribute('data-jw') || el.tagName === 'LI' || el.classList.contains('fn-note')) return false;
  const tb = el.parentElement!.closest('td, th')?.closest('table'); if (!tb) return false;
  let ok = easy.get(tb);
  if (ok === undefined) easy.set(tb, (ok = !tb.querySelector('[data-wrap], [data-anc], [style*="float"]:not(.pg-gap)')));
  const q = ok ? jfontOf(cs) : null;
  if (!q || q.kern !== 'none' || !q.plain || !/^(0px|normal)$/.test(cs.wordSpacing) || cs.whiteSpace !== 'normal' || /[^\p{L}\p{M}\p{N} .,;:()%"“”]/u.test(t.data)) return false;
  const px = (v: string) => parseFloat(v) || 0;
  const W = px(cs.width) - (cs.boxSizing === 'border-box' ? px(cs.paddingLeft) + px(cs.paddingRight) + px(cs.borderLeftWidth) + px(cs.borderRightWidth) : 0), ti = cs.textIndent, sp = exactRun(' ', cs); if (!(W > 0) || !/px$/.test(ti) || sp === null) return false;
  let sum = parseFloat(ti), first = true, edge = 0;
  const near = (d: number) => d < CLEAR && (d < NAT_EDGE + 0.5 || d < (edge ||= NAT_EDGE + 0.5 + Math.abs(cellSlack(el, zoomOf(el), slacks)))); // ở giữa: xét bằng đúng phần chênh của ô này
  for (const w of t.data.split(' ')) {
    if (!w) continue;
    const x = exactRun(w, cs); if (x === null || x > W - CLEAR) return false;
    const to = sum + (first ? 0 : sp) + x;
    if (near(Math.abs(to - W)) || (first && to > W)) return false;
    if (to > W) sum = x; else sum = to;
    first = false;
  }
  return true;
}
/** Co khoảng trắng các dòng căn đều như Word. Làm theo lượt cho cả danh sách đoạn: đo hết rồi mới ghi, ghi hết rồi mới đo lại – xen kẽ
    đo và ghi thì mỗi dòng phải dàn lại cả bảng chứa nó (Tập 4: bảng vài trăm hàng, mở tệp mất hơn một phút) */
export function fixJustify(els: HTMLElement[]) {
  const all = els.map((el) => {
    // khoảng trống ngắt trang còn lại từ lần chia trước nằm giữa đoạn: ẩn trong lúc đo, không thì chữ đầu trang dưới bị coi là vừa dòng trên
    // và mất chỗ xuống dòng (sửa phía trên xong đoạn này lệch một dòng cho tới khi mở lại tệp)
    // (đoạn chỉ có chữ thì khỏi tìm: tài liệu trộn mấy nghìn trang có hàng chục nghìn đoạn như vậy)
    const kids = !!el.firstElementChild, gaps = kids ? Array.from(el.querySelectorAll<HTMLElement>('span.pg-gap')) : [];
    // mục danh sách có danh sách con: chỉ xét phần chữ của chính mục đó, các mục con tự tính riêng
    const nest = kids && el.tagName === 'LI' && !!el.querySelector(NESTED);
    const own = () => (nest ? Array.from(el.childNodes, (n) => (n.nodeType === 3 ? (n as Text).data : n.nodeType === 1 && !(n as HTMLElement).matches(NESTED) ? (n as HTMLElement).outerHTML : '')).join('\u0001') : el.firstElementChild ? el.innerHTML : '\u0002' + (el.textContent ?? ''));
    // chữ ký: phông/cỡ/khoảng cách thừa hưởng, thụt dòng đầu, số/dấu đầu dòng (::before, kiểu nạp sau) đổi cũng phải tính lại
    let num = true; // có số, dấu tự động đứng trước chữ
    const sig = () => { const c = getComputedStyle(el), bf = getComputedStyle(el, '::before'), bc = bf.content, none = bc === 'none' || bc === 'normal'; num = !none; return `${jbEpoch}|${c.getPropertyValue('--jfe').trim()}|${el.clientWidth}|${c.fontFamily}|${c.fontSize}|${c.wordSpacing}|${c.letterSpacing}|${c.textIndent}|${c.textAlign}|${bc}|${none ? '' : `${bf.width}|${bf.fontSize}`}|${gaps.length ? own().replace(/<span class="pg-gap\b[^>]*><\/span>/g, '') : own()}`; };
    // (lề đối xứng: đoạn vắt trang đang được nới rộng, mirrorBlocks – cũng đo ở bề rộng thật)
    const disp = gaps.map((g) => g.style.display), w0 = el.dataset.mirw !== undefined ? el.style.width : null, mird0 = el.style.getPropertyValue('--mird');
    // dấu dẫn của dòng mục lục đang rộng theo chỗ xuống dòng CŨ: đẩy số trang xuống dòng dưới, dòng cuối bị coi là dòng giữa và mất thêm một chữ
    // (dòng mục lục ba dòng sau khi Hoàn tác) – đo với bề rộng 0, layoutTabs tính lại sau
    const lead = kids ? Array.from(el.querySelectorAll<HTMLElement>('.tabst.toc-d')) : [], leadW = lead.map((t) => t.style.width);
    const open = () => { gaps.forEach((g) => { g.style.display = 'none'; }); if (w0 !== null) { el.style.width = ''; if (mird0) el.style.setProperty('--mird', '0px'); } }; // trong ô bảng phần nới nằm ở --mird
    const back = () => { gaps.forEach((g, i) => { g.style.display = disp[i]; }); lead.forEach((t, i) => { t.style.width = leadW[i]; }); if (w0 !== null) { el.style.width = w0; if (mird0) el.style.setProperty('--mird', mird0); } };
    const strip = () => {
      if (nest) Array.from(el.children).forEach((c) => { if (c.matches('span.jbk')) { c.replaceWith(...Array.from(c.childNodes)); el.normalize(); } else if (!c.matches(NESTED)) unwrapJbk(c); });
      else if (kids && el.querySelector('span.jbk')) unwrapJbk(el);
    };
    return { el, sig, open, back, strip, lead, num: () => num };
  });
  all.forEach((x) => x.open());
  // đang gõ bộ gõ trong đoạn: không gỡ/bọc nút chữ (làm đứt cụm đang gõ) – chia trang sau khi gõ xong sẽ tính lại
  const typing = composing ? window.getSelection()?.focusNode ?? null : null;
  const was = new Map<HTMLElement, string>(); // chữ ký của các đoạn chỉ có chữ: tính xong mà vẫn không có thẻ nào bên trong thì giữ nguyên, khỏi đọc lại
  const todo = all.filter((x) => { const g = x.sig(); if (!x.el.firstElementChild) was.set(x.el, g); return jbSig.get(x.el) !== g; }).filter((x) => !(typing && x.el.contains(typing)));
  todo.forEach((x) => { x.lead.forEach((t) => { t.style.width = '0px'; }); x.strip(); });
  hideLeadSpace(todo.map((x) => x.el));
  const slacks = new Map<Element, number>(), easy = new Map<Element, boolean>();
  const plans = todo.map((x) => {
    const cs = getComputedStyle(x.el);
    if (!x.num() && clearLines(x.el, cs, easy, slacks)) return { ...x, z: 1, right: 0, hangP: false, slack: 0, ws: null as JWord[] | null, nat: true, plan: { segs: [] as JSeg[], brks: [] as number[], starts: [] as number[] } };
    const z = zoomOf(x.el);
    const hangP = !!cs.getPropertyValue('--jfe').trim() && !x.el.closest('td, th'); // dấu câu treo: chỉ tệp bố cục Đông Á, ngoài bảng
    const right = x.el.getBoundingClientRect().right - ((parseFloat(cs.paddingRight) || 0) + (parseFloat(cs.borderRightWidth) || 0)) * z; // mép phải vùng chữ
    const slack = cellSlack(x.el, z, slacks);
    if (!x.el.hasAttribute('data-jw') && !x.el.classList.contains('fn-note')) {
      const nw = jbWords(x.el, z), np = nw && nw.length > 1 ? planNatural(nw, x.el, cs, z, slack) : null;
      return { ...x, z, right, hangP, slack, ws: nw, nat: true, plan: np ?? { segs: [], brks: [], starts: [] } };
    }
    const ws = jbWords(x.el, z), jp = ws && ws.length >= 3 ? planJustify(ws, right, z, hangP, slack) : { segs: [], starts: [] }, plan = jp && { ...jp, brks: [] as number[] };
    return { ...x, z, right, hangP, slack, ws, nat: false, plan };
  });
  const acted: typeof plans = [];
  for (const x of plans) if (x.plan) { // từ cuối lên: vị trí phía trước không đổi
    const acts = [...x.plan.segs.map((g) => ({ at: g.from, go: () => { shrinkLine(x.el, x.ws![g.from], x.ws![g.to], g.ws, g.ls); } })), ...x.plan.brks.map((k) => ({ at: k, go: () => breakBefore(x.ws![k]) }))];
    acts.sort((a, b) => b.at - a.at).forEach((a) => a.go());
    if (acts.length) acted.push(x);
  }
  hideLeadSpace(acted.map((x) => x.el), true); // chỗ xuống dòng vừa đổi (đo sau khi đã ghi hết mọi đoạn)
  // kiểm: mọi dòng bắt đầu đúng chữ đã tính; khác (trình duyệt làm tròn khác ở dòng vừa khít) thì làm lại theo cách đo từng dòng
  const startsOf = (ws: JWord[]) => { const st = [0]; for (let i = 1; i < ws.length; i++) if (ws[i].t >= ws[i - 1].t + (ws[i - 1].b - ws[i - 1].t) / 2) st.push(i); return st.join(); };
  let slow = plans.filter((x) => {
    if (!x.plan) return true;
    if (!x.plan.segs.length && !x.plan.brks.length) return false;
    const ws = jbWords(x.el, x.z); if (!ws || ws.length !== x.ws!.length) return true;
    return startsOf(ws) !== x.plan.starts.join();
  });
  // WebKit: chữ vẫn chưa chịu ở lại dòng → co thêm từng chút cho đúng các dòng đã tính (dòng căn đều tự giãn lại đủ bề rộng)
  // mỗi lượt làm cả loạt: gỡ hết → đo hết → ghi hết → đo lại hết (từng đoạn một thì mỗi đoạn trình duyệt dàn lại cả tài liệu một lần)
  if (ROUND_RECT) for (const more of [2, 4, 7]) {
    const go = slow.filter((x) => x.plan?.segs.length);
    if (!go.length) break;
    go.forEach((x) => x.strip()); hideLeadSpace(go.map((x) => x.el));
    const words = go.map((x) => jbWords(x.el, x.z)), left = new Set<(typeof slow)[number]>(slow.filter((x) => !go.includes(x)));
    const ok = go.map((x, n) => ({ x, ws: words[n]! })).filter(({ x, ws }) => { if (ws && ws.length === x.ws!.length) return true; left.add(x); return false; });
    for (const { x, ws } of ok) {
      const acts = [...x.plan!.segs.map((g) => { let n = 0; for (let k = g.from + 1; k <= g.to; k++) n += ws[k].ns; return { at: g.from, go: () => { shrinkLine(x.el, ws[g.from], ws[g.to], g.ws - more / Math.max(1, n), g.ls); } }; }), ...x.plan!.brks.map((k) => ({ at: k, go: () => breakBefore(ws[k]) }))];
      acts.sort((p, q) => q.at - p.at).forEach((q) => q.go());
    }
    hideLeadSpace(ok.map(({ x }) => x.el), true);
    ok.forEach(({ x, ws }) => { const now = jbWords(x.el, x.z); if (!now || now.length !== ws.length || startsOf(now) !== x.plan!.starts.join()) left.add(x); });
    slow = slow.filter((x) => left.has(x));
  }
  slow.forEach((x) => x.strip());
  fixSlow(slow.filter((x) => !x.nat));
  todo.forEach((x) => jbSig.set(x.el, (x.el.firstElementChild ? undefined : was.get(x.el)) ?? x.sig()));
  all.forEach((x) => x.back());
}
/** Kiểu giãn dòng của khối (data-lr): 'x' chính xác, 'a' tối thiểu, không có = bội số. CSS .ed dời chữ trong hộp dòng theo kiểu đó */
export function markLineRule(root: ParentNode, roots?: HTMLElement[] | null) {
  within(root, roots, 'p, li, h1, h2, h3, h4, h5, h6').forEach((el) => {
    const v = el.style.lineHeight;
    const r = !v || /--lhf|^[\d.]+$|normal/.test(v) ? '' : /max\(/.test(v) ? 'a' : 'x';
    if ((el.dataset.lr ?? '') !== r) { if (r) el.dataset.lr = r; else delete el.dataset.lr; }
    // giãn dòng chính xác mà chữ trong đoạn khác cỡ, khác phông với đoạn: trình duyệt nới hộp dòng thêm 1–3 px mỗi dòng (hai đường chân chữ
    // lệch nhau), Word giữ đúng số đã đặt → CSS [data-lx] bỏ hộp dòng riêng của các khúc chữ
    const fs = el.style.fontSize, ff = el.style.fontFamily;
    const lx = r === 'x' && Array.from(el.querySelectorAll<HTMLElement>('span[style*="font-"], sup, sub')).some((s) => !s.style.length || (s.style.fontSize && s.style.fontSize !== fs) || (s.style.fontFamily && s.style.fontFamily !== ff));
    if (lx !== (el.dataset.lx !== undefined)) { if (lx) el.dataset.lx = ''; else delete el.dataset.lx; }
  });
}
/* Chia trang đo hộp dòng ở vị trí tự nhiên: độ dời chữ trong dòng chỉ là vị trí vẽ chữ như Word (phần giãn bội số nằm dưới chữ,
   chính xác: chân chữ ở 80 %), không đổi chiều cao dòng – mọi tọa độ dọc đo trong phiên này (Y0, linesOf, positionOfLine…) đã trừ
   độ dời đó (shSession/shOf), không bật tắt lớp trên vùng soạn thảo nữa. */
export function paginate(flow: HTMLElement, ed: HTMLElement, o: PaginateOpts): number {
  const roots = preScope(ed, o);
  markLineRule(ed, roots);
  return shSession(ed, () => paginateIn(flow, ed, o, roots));
}
/* Các bước chuẩn bị theo TỪNG ĐOẠN trước khi chia trang (quy tắc giãn dòng, căn đều + chỗ xuống dòng như Word, dấu tab, dòng rỗng có số)
   quét cả tài liệu mất 80–150 ms ở tài liệu 130 trang – mỗi phím gõ đều phải chờ. Khi biết khối cấp cao nào vừa bị sửa (chia lại từng
   phần) thì chỉ làm lại trong các khối đó: đoạn khác đã làm ở lần trước và không đổi. Làm lại cả tài liệu (trả null) khi chưa biết khối
   bị sửa, khi điều kiện chung đổi (co chữ căn đều --jws, bố cục Đông Á --jfe, bước tab mặc định --dtab, bề rộng/phông vùng soạn thảo,
   phông chữ vừa nạp xong) hoặc phần sửa trải quá nhiều khối. */
const PRE_ENV = new WeakMap<HTMLElement, string>();
function preScope(ed: HTMLElement, o: PaginateOpts): HTMLElement[] | null {
  const cs = getComputedStyle(ed);
  const env = [cs.getPropertyValue('--jws'), cs.getPropertyValue('--jfe'), cs.getPropertyValue('--dtab'), cs.width, cs.fontFamily, cs.fontSize, jbEpoch].join('|'); // jbEpoch: phông vừa nạp xong
  const top = (n: HTMLElement | null | undefined) => { let e = n && n !== ed && ed.contains(n) ? n : null; while (e && e.parentElement !== ed) e = e.parentElement; return e; };
  const a = top(o.from), b = top(o.to) ?? a;
  let roots: HTMLElement[] | null = null;
  if (a && b && PRE_ENV.get(ed) === env && !(window as unknown as { __pgFull?: boolean }).__pgFull) {
    roots = [];
    for (let e: Element | null = a; e && roots.length <= 300; e = e.nextElementSibling) { roots.push(e as HTMLElement); if (e === b) break; }
    if (roots[roots.length - 1] !== b) roots = null;
  }
  if (!roots) PRE_ENV.set(ed, env);
  return roots;
}
/** Chrome trên Android (và Linux màn hình mật độ cao) vẽ chữ theo phần lẻ điểm ảnh thì dời ascent sang descent 1 px ở những cỡ chữ mà descent
 *  bị làm tròn xuống (Times 12 pt: 13/4 thay vì 14/3, còn 13 pt vẫn 15/4). Chân chữ của thẻ đoạn (cỡ của kiểu) và của chữ trong đoạn lệch nhau
 *  → khung dòng thẻ đoạn lòi ra, mỗi dòng cao dôi ~0,2–0,5 px, dồn vài trang là đẩy sớm mấy dòng (góp ý 26/12, tệp BCĐXCT trên điện thoại) */
let subCtx: CanvasRenderingContext2D | null | undefined;
export function descentShifted(): boolean {
  if (subCtx === undefined) subCtx = typeof document === 'undefined' || /jsdom/i.test(navigator.userAgent) ? null : document.createElement('canvas').getContext('2d');
  if (!subCtx) return false;
  return ['Times New Roman', 'Arial'].some((f) => { subCtx!.font = `16px "${f}"`; const m = subCtx!.measureText('x'); return m.fontBoundingBoxAscent === 13 && m.fontBoundingBoxDescent === 4; });
}
const STRUT_SEL = 'p, li, h1, h2, h3, h4, h5, h6';
export function clearStrut(e: HTMLElement) { e.removeAttribute('data-stf'); e.style.removeProperty('--stf'); if (!e.getAttribute('style')) e.removeAttribute('style'); }
/** Đoạn mà mọi chữ cùng một cỡ khác cỡ của thẻ đoạn: cho thẻ đoạn mang đúng cỡ chữ đó khi dàn trang (data-stf, --stf – chỉ là dấu bố cục, không lưu) */
function markStrut(ed: HTMLElement, roots: HTMLElement[] | null) {
  if (!descentShifted()) return;
  const set: [HTMLElement, number][] = [];
  for (const el of within(ed, roots, STRUT_SEL)) {
    if (el.closest('.toc, .kobj, .wsh, .pg-ovl') || el.querySelector('p, li')) continue;
    let s = 0;
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let t: Node | null; (t = w.nextNode());) {
      const pe = t.parentElement!;
      if (!(t.nodeValue ?? '').replace(/\u200b/g, '') || pe.closest('.pg-gap, .tabst, .kobj, .eq, .hid, .hpm, del, .chart, svg, sup, sub')) continue;
      const f = pe === el ? NaN : parseFloat(getComputedStyle(pe).fontSize);
      if (s && Math.abs(f - s) < 0.05) continue;
      if (s || !(f > 0)) { s = 0; break; }
      s = f;
    }
    if (s && Math.abs(s - parseFloat(getComputedStyle(el).fontSize)) > 0.05) set.push([el, s]);
  }
  for (const [el, s] of set) { el.dataset.stf = '1'; el.style.setProperty('--stf', s + 'px'); }
}
function paginateIn(flow: HTMLElement, ed: HTMLElement, o: PaginateOpts, roots: HTMLElement[] | null): number {
  within(ed, roots, '[data-stf]').forEach(clearStrut);
  markRoom(ed, roots);
  syncFontLines(ed, roots, o.wcOff);
  if (fontTouched.size) { const l = [...fontTouched].filter((e) => ed.contains(e)); [...fontTouched].forEach((e) => { if (!e.isConnected || ed.contains(e)) fontTouched.delete(e); }); if (l.length) syncFontLines(ed, l); }
  markStrut(ed, roots);
  syncCspRules(ed, roots);
  markJustify(ed, roots);
  markBlankNumbered(ed, roots);
  markSpaceRuns(ed, roots);
  markHiddenMarks(ed, roots);
  fitWideImages(ed, roots);
  markCtxNeighbors(ed, roots);
  ed.querySelectorAll('[data-cut]').forEach((e) => e.removeAttribute('data-cut')); // đọc màu viền, nền thật; Writer gọi cutShade sau khi chia trang
  markBoxes(ed);
  markTbClear(ed);
  // đoạn có tab đang nới rộng theo lề đối xứng của lần chia trang trước: trả bề rộng thật rồi mới đo tab (đo ở bề rộng nới thì dòng mục lục
  // thừa đúng phần nới, số trang rơi xuống dòng); mirrorBlocks đặt lại sau khi chia trang
  within(ed, roots, '[data-mirw]').forEach((b) => { if (b.querySelector('.tabst')) clearMirror(b); });
  layoutTabs(ed, null, roots);
  const sel = saveSel(ed);
  // khoảng ngắt trang cũ (khối float) trong đoạn vừa bị rút ngắn thò xuống các đoạn sau, làm hẹp dòng của chúng: ẩn hết trong lúc tính
  const old = within(ed, roots, 'span.pg-gap').filter((g) => g.style.float || g.style.cssFloat), oldD = old.map((g) => g.style.display);
  old.forEach((g) => { g.style.display = 'none'; });
  cellRoom(ed, roots);
  fixJustify(within(ed, roots, '[data-jw]').concat(naturalEdge(ed, roots)));
  old.forEach((g, i) => { g.style.display = oldD[i]; });
  layoutTabs(ed, (blk) => !!blk.querySelector('span.jbk'), roots); // chỗ ngắt dòng vừa đổi: tab căn phải của đoạn đó tính lại
  // khổ trang theo section: trang đầu từng section (dựng dần khi gặp dấu ngắt section), hình học trang theo đó
  let starts: SecStart[] = [{ pg: 0, sec: 0 }];
  let G = pageGeo(o, starts);
  const Tsec = (pg: number, sec: number) => o.topAt?.(pg, sec) ?? o.secs?.[sec]?.t ?? o.top;
  const Bsec = (pg: number, sec: number) => o.bottomAt?.(pg, sec) ?? o.secs?.[sec]?.b ?? o.bottom;
  // Chú thích cuối trang: chỗ chừa ở chân trang pg = vạch ngăn + chú thích của các số tham chiếu đã xếp vào trang đó. Lớn dần khi
  // các dòng phía trên được nhận vào trang (B đọc lúc dùng) – dòng/hàng có số tham chiếu chỉ ở lại khi còn đủ chỗ cho chú thích của nó
  const fnRefs: HTMLElement[] = o.fn ? Array.from(ed.querySelectorAll<HTMLElement>('sup.fnref')) : [];
  const fnOn = fnRefs.length > 0;
  const fnOld = FN_PG.get(ed) ?? new Map<HTMLElement, number>();
  const fnPg = new Map<HTMLElement, number>(), fnAt = new Map<number, Map<HTMLElement, number>>();
  // − FN_SLACK: dòng thân bài vừa khít trên vạch ngăn thì Word vẫn giữ (E-HSMT trang 9: còn dư 0,3 px theo số đo của Word, trong khi
  // dòng của trình duyệt dồn thấp hơn ~0,5 px ở cuối trang)
  const FN_SLACK = 0.5;
  const fnRes = (pg: number) => { const m = fnAt.get(pg); if (!m || !m.size) return 0; let s = o.fn!.sep - FN_SLACK; for (const v of m.values()) s += v; return s; };
  const fnPut = (r: HTMLElement, pg: number) => {
    const old = fnPg.get(r);
    if (old === pg) return;
    if (old !== undefined) fnAt.get(old)?.delete(r);
    fnPg.set(r, pg);
    let m = fnAt.get(pg); if (!m) fnAt.set(pg, (m = new Map()));
    m.set(r, o.fn!.h(r, G.sec(pg)));
  };
  /** chỗ phải chừa THÊM ở trang pg nếu các số tham chiếu rs cùng nằm trên trang đó */
  const fnNeed = (rs: HTMLElement[], pg: number) => {
    let s = 0; for (const r of rs) if (fnPg.get(r) !== pg) s += o.fn!.h(r, G.sec(pg));
    return s > 0 && !fnAt.get(pg)?.size ? s + o.fn!.sep : s;
  };
  const NO_REFS: HTMLElement[] = [];
  const fnOf = (el: HTMLElement): HTMLElement[] => (fnOn && el.querySelector('sup.fnref') ? Array.from(el.querySelectorAll<HTMLElement>('sup.fnref')) : NO_REFS);
  const T = (pg: number) => Tsec(pg, G.sec(pg)), B = (pg: number) => Bsec(pg, G.sec(pg)) + (fnOn ? fnRes(pg) : 0);
  const usable = (pg: number) => G.h(pg) - T(pg) - B(pg);
  /** section sec bắt đầu ở trang pg (bỏ các mốc cũ từ section đó trở đi) */
  const startSec = (pg: number, sec: number) => { starts = starts.filter((x) => x.sec < sec && x.pg < pg).concat({ pg, sec }); G = pageGeo(o, starts); };
  let fr = flow.getBoundingClientRect();
  const z = exactZoom(fr.height / (flow.offsetHeight || 1) || 1, o.zoom);
  const Y0 = (el: Element) => (natRect(el, z).top - fr.top) / z; // tọa độ tự nhiên (đo): đã trừ độ dời chữ trong dòng
  const Hh = (el: HTMLElement) => el.getBoundingClientRect().height / z;
  const mt = (el: HTMLElement) => parseFloat(getComputedStyle(el).marginTop) || 0;
  // khối cấp cao chứa phần bị sửa (phần chia trang cũ phía trên còn đúng)
  let fromTop: HTMLElement | null = o.from && ed.contains(o.from) && o.from !== ed ? o.from : null;
  while (fromTop && fromTop.parentElement !== ed) fromTop = fromTop.parentElement;
  const ovl0 = flow.querySelector<HTMLElement>(':scope > .pg-ovl');
  const incr = !!fromTop && !ed.querySelector(':scope > .pg-sp');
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
  /** khối cuối còn chiếm chỗ trên trang: tệp Word hay kết thúc bằng đoạn ẩn (chữ ẩn) – khối ẩn đo ra 0 nên số trang thành 1, mất hết khuôn trang */
  const lastShown = (): HTMLElement | undefined => { let k = blocks.length - 1; while (k > 0 && !blocks[k].getClientRects().length) k--; return blocks[k]; };
  const isHeading = (el: HTMLElement) => /^H[1-6]$/.test(el.tagName) || el.dataset.keep === '1' || isHidden(el);
  /** bảng bao chữ còn chỗ cho chữ bên cạnh */
  const frSel = ed.dataset.frsel, isFrame = (el: HTMLElement) => !!frSel && el.matches(frSel); // đoạn trong khung của kiểu (frame.ts)
  const isSideFloat = (el: HTMLElement) => isFrame(el) || el.tagName === 'TABLE' && /^(left|right)$/.test(el.style.float) && el.offsetWidth < (el.parentElement?.clientWidth ?? 0) - 48;
  const oldStart = new Map<HTMLElement, number>(); // khối bắt đầu trang ở lần chia trước (phía sau chỗ sửa) → số trang
  const prevRun = LAST.get(ed);
  const oldN = prevRun?.n ?? 1;
  const startsPage = (b: HTMLElement, prev: HTMLElement | undefined) => b.dataset.push === '1' || !!(prev?.classList.contains('brk') && prev.style.height);
  if (incr && fi >= 0) {
    // khối phía trước chỉ phụ thuộc khối sửa qua: đề mục giữ cùng đoạn sau (đẩy theo sang trang), dấu ngắt (cao theo lề trên khối sau)
    i0 = fi;
    // chữ đang nằm cạnh một bảng bao chữ: chia lại từ chính bảng đó (độ dời của chữ khác độ dời của phần sau bảng)
    for (let k = i0 - 1; k >= 0 && k > i0 - 200; k--) if (isSideFloat(blocks[k])) { const b = blocks[k].getBoundingClientRect(), e = blocks[i0].getBoundingClientRect(); if (b.bottom > e.top + 1) i0 = k; break; }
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
  // chia lại từng phần: số tham chiếu ở các khối phía trên chỗ chia lại giữ trang cũ
  const fnBlk = new Map<HTMLElement, number>();
  if (fnOn) {
    const idx = new Map(blocks.map((b, i) => [b, i] as const));
    for (const r of fnRefs) { let b: HTMLElement | null = r; while (b && b.parentElement !== ed) b = b.parentElement; const i = b ? idx.get(b) : undefined; if (i !== undefined) fnBlk.set(r, i); }
    if (incr && i0 > 0) for (const r of fnRefs) { const i = fnBlk.get(r), pg = fnOld.get(r); if (i !== undefined && i < i0 && pg !== undefined) fnPut(r, pg); }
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
    if (clearInside(b)) mut = true;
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
  const splittable = (el: HTMLElement) => !composingIn(el) && !isFrame(el) && !(el.tagName === 'TABLE' || el.classList.contains('cols') || el.classList.contains('brk') || el.classList.contains('chart') || el.querySelector('table'));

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
  const bands: { grp: number; table: HTMLTableElement; row: HTMLTableRowElement; pg: number; hdr: boolean; whole?: boolean }[] = [];
  let grpSeq = 0;
  const CELL_BLOCK = 'p, li, h1, h2, h3, h4, h5, h6, .caption';
  const rowLossC = new Map<HTMLTableRowElement, number>();
  const rowLoss = (r: HTMLTableRowElement): number => {
    let v = rowLossC.get(r); if (v !== undefined) return v;
    v = 0; let best = -1; const rh = Hh(r);
    for (const c of Array.from(r.cells)) {
      if ((c.rowSpan || 1) > 1) continue;
      const ow = cellOwners(c); if (!ow.length) continue;
      const h = Y0(ow[ow.length - 1]) + Hh(ow[ow.length - 1]) - Y0(ow[0]);
      if (h > best) { best = h; v = h < rh * 0.5 - 4 ? 0 : ow.reduce((a, e) => a + lineLoss(e, z), 0); }
    }
    rowLossC.set(r, v); return v;
  };
  const blkLossC = new Map<HTMLElement, number>();
  const blkLoss = (b: HTMLElement): number => {
    let v = blkLossC.get(b); if (v !== undefined) return v;
    v = b.tagName === 'TABLE' ? Array.from((b as HTMLTableElement).rows).reduce((a, r) => a + (r.classList.contains('pg-gap') ? 0 : rowLoss(r)), 0) : lineLoss(b, z);
    blkLossC.set(b, v); return v;
  };
  /** phần hụt dồn từ lề trên trang pg tới mép trên khối i */
  const lossTo = (i: number, pg: number): number => {
    let s = 0; const y0 = G.top(pg) + T(pg);
    for (let k = i - 1; k >= 0; k--) {
      if (vTop[k] === undefined || isHidden(blocks[k])) { if (vTop[k] === undefined) break; continue; }
      if (blocks[k].classList.contains('brk')) { if (G.at(vTop[k]) < pg) break; continue; }
      const h = Hh(blocks[k]);
      if (vTop[k] >= y0 - 2) { s += blkLoss(blocks[k]); continue; }
      const bot = k + 1 < blocks.length && vTop[k + 1] !== undefined ? vTop[k + 1] : y0;
      if (blocks[k].tagName !== 'TABLE' && bot > y0 && h > 0) s += blkLoss(blocks[k]) * Math.min(1, (bot - y0) / h);
      break;
    }
    return s;
  };
  /** các phần của trang pg nằm trên đỉnh hàng đang xét: phần hụt của chúng chỉ tính khi có dòng sát lề dưới (đo mọi hàng của bảng dài thì gõ chậm) */
  const rowAcc: { pg: number; base: number; rows: [HTMLTableRowElement, number][] } = { pg: -1, base: -1, rows: [] };
  const rowAccLoss = (): number => (rowAcc.base >= 0 ? lossTo(rowAcc.base, rowAcc.pg) : 0) + rowAcc.rows.reduce((a, [r, f]) => a + f * rowLoss(r), 0);
  /** Phần giãn dòng bội số (px) nằm dưới dòng chữ của đoạn own */
  const extraOf = (own: HTMLElement, lh: number) => {
    const cs = getComputedStyle(own), l0 = parseFloat(cs.lineHeight) || 1;
    return Math.max(0, lh - (lh / l0) * (parseFloat(cs.getPropertyValue('--lhf')) || DEFAULT_LHF) * (parseFloat(cs.fontSize) || 0));
  };
  /** Chỗ còn lại dưới dòng j của đoạn own (trong khối thứ i) tới lề dưới lim, tính như Word: đáy HỘP DÒNG đúng số lẻ (không phải khung chữ trình
   *  duyệt đã làm tròn), cộng phần hụt dồn từ đầu trang. Dòng giữa đoạn: phần giãn dòng bội số được vượt lề dưới. null = không áp dụng (dòng xa mép
   *  trang, giãn dòng chính xác/tối thiểu, dòng có hình, dòng cuối của đoạn giãn bội số – giữ luật theo đáy nét chữ).
   *  Đo trên PDF Word: dòng ở lại khi ≥ −0,1 px, sang trang khi ≤ −0,5 px (9 tập, 66 dòng sát mép). */
  const exactRoom = (i: number, el: HTMLElement, own: HTMLElement, lines: Line[], pid: number[], j: number, lim: number, pg: number): number | null => {
    const L = lines[j], lh0 = lim - L.bottom - shift;
    if (Math.abs(lh0) > 6 || own.dataset.lr || el.dataset.lr || !/^(P|LI|H[1-6])$/.test(own.tagName)) return null;
    const lh = textLh(own), hL = L.bottom - L.top;
    if (hL > lh + 1.2 || hL < lh * 0.6) return null;
    const extra = extraOf(own, lh), last = j === pid.lastIndexOf(pid[j]);
    if (last && extra > 0.3) return null;
    const first = pid.indexOf(pid[j]), n = pid.lastIndexOf(pid[j]) - first + 1;
    const lastL = lines[pid.lastIndexOf(pid[j])];
    const raw = lh0 - (lh - hL) / 2 - boxDelta(own, Y0(own), Hh(own), lines[first], lastL) + (last ? 0 : extra);
    if (raw > LOSS_MAX || raw < -1) return raw; // phần hụt cả trang không quá LOSS_MAX: không đổi được kết quả thì khỏi đo
    let loss = lossTo(i, pg) + lineLoss(own, z) * (j - first + 1) / n;
    if (own !== el) for (const li of Array.from(el.querySelectorAll<HTMLElement>('li'))) { // các mục phía trên trong cùng danh sách, cùng trang
      if (li === own) break;
      if (!li.querySelector('p, li') && Y0(li) + shift >= G.top(pg) + T(pg) - 2) loss += lineLoss(li, z);
    }
    return raw - loss;
  };
  /** Dòng CUỐI của đoạn giãn bội số nằm sát lề dưới – đo trên PDF Word (15 tệp, 60 đoạn):
   *  – trang không có chú thích: như dòng giữa đoạn, phần giãn dòng nằm dưới chữ được vượt lề (E-HSMT trang 180: Word giữ, đáy nét chữ quá lề 0,6 px
   *    theo khung chữ đã làm tròn của trình duyệt); giãn trên 1,2 lần thì không (BCĐXCT trang 6);
   *  – trang có chú thích: phải đủ chỗ cho cả phần giãn dòng lẫn khoảng cách sau đoạn (E-HSMT trang 82, 182).
   *  true/false = giữ lại / sang trang; null = giữ luật theo đáy nét chữ */
  const lastFits = (i: number, el: HTMLElement, own: HTMLElement, first: Line, L: Line, lim: number, pg: number): boolean | null => {
    const fnPg = fnOn && fnRes(pg) > 0, d = lim - L.bottom - shift;
    if (own.dataset.lr || el.dataset.lr || d < -4 || d > (fnPg ? 24 : 1) || !/^(P|LI|H[1-6])$/.test(own.tagName)) return null;
    const lh = textLh(own), hL = L.bottom - L.top, extra = extraOf(own, lh);
    if (hL > lh + 1.2 || hL < lh * 0.6 || (!fnPg && !(extra > 0.3 && extra < 3.1))) return null;
    const box = d - (lh - hL) / 2 - boxDelta(own, Y0(own), Hh(own), first, L) - lossTo(i, pg) - lineLoss(own, z);
    if (!fnPg) return box + extra >= -EDGE_TOL ? true : null;
    return box - (own === el ? parseFloat(getComputedStyle(own).marginBottom) || 0 : 0) >= -EDGE_TOL ? null : false;
  };
  const cellOwners = (c: HTMLTableCellElement) => Array.from(c.querySelectorAll<HTMLElement>(CELL_BLOCK)).filter((e) => e.closest('td, th') === c && !e.querySelector(CELL_BLOCK));
  /** Lên kế hoạch ngắt một hàng qua (các) trang theo dòng chữ trong từng ô. false: không dòng nào của hàng vừa trang hiện tại */
  /** ô bắt đầu bằng danh sách: khối đệm đầu ô phải là KHỐI (đẩy cả danh sách xuống) – float chỉ đẩy dòng chữ, dấu đầu dòng (định vị
   *  theo mục) ở lại đỉnh ô, tách khỏi chữ */
  const listFirst = (cell: HTMLElement): boolean => { let e = cell.firstElementChild; while (e && e.classList.contains('pg-gap')) e = e.nextElementSibling; return !!e && (e.tagName === 'UL' || e.tagName === 'OL'); };
  /** khối nội dung liền trước trong cùng ô/khối chứa (bỏ qua khối đệm chia trang) */
  const prevBlock = (el: HTMLElement): HTMLElement | null => { let e = el.previousElementSibling as HTMLElement | null; while (e && e.classList.contains('pg-gap')) e = e.previousElementSibling as HTMLElement | null; return e; };
  let rowCut = false; // splitRow vừa chạy có thật sự dời dòng nào sang trang sau không (trả true cũng có thể là "hàng vẫn vừa")
  const splitRow = (t: HTMLTableElement, row: HTMLTableRowElement, pg0: number, hdrH: number, hdr: HTMLTableRowElement[], force = false, keepFit = false, whole = false): boolean => {
    const grp = ++grpSeq;
    rowCut = false;
    const pend: { op: PlanOp; pg: number; ci: number }[] = [];
    let anyFit = false, oldMax = -Infinity, newMax = -Infinity;
    let cellNoFit = false; // có ô không giữ lại được dòng nào ở trang đầu của hàng
    const pages = new Set<number>();
    const cellMax = new Map<HTMLElement, number>(); // đáy chữ mới từng ô (tọa độ ảo)
    const vaCells: HTMLElement[] = [], vpads: Extract<PlanOp, { kind: 'rpad' }>[] = [];
    const vaFit: { op: Extract<PlanOp, { kind: 'rpad' }>; ci: number; top: number; ch: number; m1: number; mid: boolean }[] = [];
    const vaCut: { ci: number; cell: HTMLTableCellElement; bot: number; mid: boolean }[] = []; // ô căn giữa/căn dưới bị ngắt
    let pieceB = -Infinity; // đáy phần hàng ở lại trang đầu: theo dòng cuối còn ở lại của các ô bị ngắt
    const undoVa = () => { for (const c of vaCells) delete c.dataset.pgva; };
    const rowB0 = Y0(row) + shift + Hh(row);
    // cả hàng sang trang sau (whole): ô căn giữa/căn dưới giữ đúng chỗ của chữ trong hàng như khi chưa ngắt – đo TRƯỚC khi ép căn trên
    // viền trên/dưới của phần bảng ở mỗi trang là viền NGOÀI của bảng (data-bt: bề dày thật, px); trình duyệt vẽ tối thiểu 1 px và chỉ tính nửa
    // viền đáy trong padB → edge = phần Word cần thêm (viền 0,75 pt: +0,5 px; 0,5 pt: −0,17 px)
    const cb0 = row.cells[0] ? getComputedStyle(row.cells[0]) : null, bw = (v?: string) => parseFloat(v ?? '') || 0;
    const cT = bw(cb0?.borderTopWidth), cB = bw(cb0?.borderBottomWidth), bt = (t.dataset.bt ?? '').split(',').map(Number);
    const tru = (w: number, c: number) => (w > 0 ? w : c > 0 && c <= 1 ? 2 / 3 : c);
    const edge = tru(bt[1], cB) - cB / 2 - (cT ? cT - Math.min(cT, tru(bt[0], cT)) : 0);
    const natRel = whole ? Array.from(row.cells).map((cell) => { const o = cellOwners(cell)[0]; return o ? Y0(o) - Y0(cell) : 0; }) : [];
    // ô căn giữa/căn dưới: ép căn trên (data-pgva) cho CẢ HÀNG một lượt rồi mới đo – ghi từng ô rồi đo ngay buộc trình duyệt dựng lại bố
    // cục mỗi ô một lần (bảng 6–8 cột vắt qua vài chục trang: hàng trăm lần cho một lần Enter làm tràn trang)
    const vas = Array.from(row.cells).map((cell) => getComputedStyle(cell).verticalAlign);
    Array.from(row.cells).forEach((cell, ci) => { if (vas[ci] === 'middle' || vas[ci] === 'bottom') { cell.dataset.pgva = '1'; vaCells.push(cell); } });
    Array.from(row.cells).forEach((cell, ci) => {
      const ccs = getComputedStyle(cell);
      const padT = (parseFloat(ccs.paddingTop) || 0) + (parseFloat(ccs.borderTopWidth) || 0);
      // Word: dòng ở lại trang chỉ khi cả lề dưới ô và viền dưới của hàng còn nằm trong lề trang (không cho vượt dù nửa điểm ảnh)
      const padB = (parseFloat(ccs.paddingBottom) || 0) + (parseFloat(ccs.borderBottomWidth) || 0) / 2;
      let cs = 0; // độ dời riêng của ô này
      // cả hàng sang trang, hoặc hàng mở đầu nhóm gộp bị ngắt: ô gộp dọc bắt đầu ở hàng này trải xuống các hàng dưới, chữ căn giữa của nó nằm sâu trong nhóm. Chỗ dời của chữ đó
      // không làm hàng cao thêm → không tính vào độ dời của bảng (trước đây các hàng sau bị coi là thấp hơn cả nửa trang, ngắt giữa trang)
      const spanCell = (whole || !force) && (cell.rowSpan || 1) > 1 && Array.from(row.cells).some((c) => (c.rowSpan || 1) === 1), max0 = [oldMax, newMax];
      let cellFit = false, cellLines = 0, cellBot = -Infinity;
      // bảng lồng trong ô: mỗi hàng của bảng con là một "dòng" không cắt đôi, sang trang bằng hàng trống chèn vào bảng con
      const nest = Array.from(cell.querySelectorAll<HTMLTableRowElement>('table tr')).filter((r) => r.closest('table')!.parentElement!.closest('td, th') === cell && !r.classList.contains('pg-gap'));
      const owners: HTMLElement[] = nest.length ? [...cellOwners(cell), ...nest].sort((a, b) => (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1)) : cellOwners(cell);
      // Word: ô căn giữa/căn dưới của hàng bị ngắt qua trang – nội dung vừa phần trang trên thì căn trong PHẦN ĐÓ (không căn theo cả
      // hàng trải hai trang); không vừa thì chạy như căn trên. Ép căn trên (data-pgva) rồi đệm đầu ô bằng khối float.
      const va = vas[ci];
      let cs0 = 0; // khối đệm đã đặt ở đầu ô (nội dung vừa trọn phần trang trên)
      let wOff = 0; // cả hàng sang trang: độ lệch của chữ so với đỉnh ô (ô căn giữa/căn dưới)
      if (whole && owners.length && (va === 'middle' || va === 'bottom')) wOff = Math.max(0, natRel[ci] - (Y0(owners[0]) - Y0(cell)));
      else if (va === 'middle' || va === 'bottom') {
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
          const blk = listFirst(cell);
          if (off > 0.3) { const op = { kind: 'rpad' as const, cell, height: blk ? off : off + m1, first: true, block: blk }; vpads.push(op); vaFit.push({ op, ci, top: cTop + shift, ch, m1: blk ? 0 : m1, mid: va === 'middle' }); cs = off; cs0 = off; }
        }
      }
      for (const ow of owners.length ? owners : [cell]) {
        const sub = ow.tagName === 'TR' ? (ow as HTMLTableRowElement) : null;
        let ls = sub ? [] : linesOf(ow, fr, z);
        // đoạn trống (chỗ ký tên, dòng cách) không có dòng chữ: cả đoạn là một dòng
        if (!ls.length && ow !== cell) { const y = Y0(ow), h = Hh(ow); if (h > 0.5) ls = [{ top: y, bottom: y + h }]; }
        let pushed = ow === cell; // ô không có đoạn: không đẩy được cả ô → chèn khoảng trống trước dòng
        // khung chữ đo được thấp hơn hộp dòng (nửa khoảng giãn dòng ở dưới) – Word xét cả hộp dòng
        const ocs = getComputedStyle(ow);
        const lhpx = sub ? 0 : parseFloat(ocs.lineHeight) || 0, tlh = ow === cell || sub ? lhpx : textLh(ow);
        // giãn dòng bội số > 1: phần giãn nằm DƯỚI dòng, Word cho nó vượt lề dưới ở dòng GIỮA đoạn (Tập 8 trang 42, 50: chữ 11 giãn 1,1
        // còn dư 0,3 px dưới phần dòng đơn vẫn ở lại); dòng cuối đoạn thì tính cả
        const slack = ow.dataset.lr ? 0 : Math.max(0, lhpx - (parseFloat(ocs.getPropertyValue('--lhf')) || 99) * (parseFloat(ocs.fontSize) || 0));
        // dòng cuối của đoạn: Word chỉ để lại trang khi cả khoảng cách sau đoạn còn vừa
        const after = ow === cell ? 0 : Math.max(0, parseFloat(ocs.marginBottom) || 0);
        // Word 2013+ (chế độ tương thích 15) giữ kiểm soát dòng mồ côi/góa cả trong ô bảng: đoạn 2–3 dòng không bị cắt đôi, đoạn dài
        // để lại ít nhất 2 dòng ở cuối trang và mang ít nhất 2 dòng sang trang sau – trừ đoạn/kiểu tắt widowControl (data-wc="0";
        // các tập thiết kế tắt ở kiểu Normal nên đoạn 3 dòng trong ô vẫn ngắt 2 + 1). Đo trên PDF Word Phụ lục 2 (ô "Trung bình" 2 dòng
        // cuối trang: cả hàng sang trang) và tệp giải trình chế độ 14 (để 1 dòng đầu đoạn ở cuối trang). Dòng đã xét là vừa chỉ ghi
        // tạm (acc) tới khi biết chỗ ngắt.
        const wcOn = !!o.compat15 && ow !== cell && ow.dataset.wc !== '0';
        let seg0 = 0; // dòng đầu của phần đoạn nằm trên trang đang xét
        let acc: [number, number, number, number][] = []; // [dòng, trang, đáy] chờ ghi nhận
        const commit = (upTo: number) => { for (const [jj, pg, b, ld] of acc) if (jj < upTo) { if (pg === pg0) { anyFit = true; cellFit = true; cellBot = Math.max(cellBot, b + ld); } newMax = Math.max(newMax, b); if (cellMax.has(cell)) cellMax.set(cell, Math.max(cellMax.get(cell)!, b)); } acc = []; }; // ô cao nhất tính tới dòng CUỐI của ô (chọn nhầm ô thì đệm chiều cao tối thiểu không đẩy được đáy hàng)
        cellLines += ls.length;
        for (let j = 0; j < ls.length; j++) {
          let L = ls[j];
          oldMax = Math.max(oldMax, L.bottom + shift);
          let vt = L.top + shift + cs, vb = L.bottom + shift + cs;
          let pgL = G.at(vt);
          const lim = G.top(pgL) + G.h(pgL) - B(pgL);
          let lead = Math.max(0, (lhpx - (L.bottom - L.top)) / 2);
          // dòng của Word cao hơn dòng của trình duyệt ~0,01 px (làm tròn đơn vị nội bộ) → tới cuối trang Word thấp hơn ~0,4 px:
          // trừ phần dồn đó khi xét dòng sát lề dưới (đo trên PDF Word: bảng dài vài chục trang mới khớp từng trang)
          // Phần dồn sinh ra ở ranh giới HÀNG (Word làm tròn chiều cao từng hàng), không phải ở từng dòng: bảng nhiều hàng ngắn thì
          // cuối trang Word thấp hơn ~0,6–0,8 px (Tập 1 trang 127: 17 hàng), còn ô dài chạy suốt trang thì gần như không lệch (E-HSMT
          // trang 26: 43 dòng trong 2 hàng, lệch chưa tới 0,1 px – trừ đủ W_DRIFT thì dòng cuối vừa khít bị đẩy oan)
          // Nay tính thẳng phần hụt đó (rowAcc: từ đầu trang tới đỉnh hàng; các dòng phía trên trong ô) thay cho mức ước lượng.
          const near = Math.abs(lim - vb) < 8 && !ow.dataset.lr && L.bottom - L.top <= tlh + 1.2;
          let fits = vb + lead + (j === ls.length - 1 ? after : -Math.min(slack, 2 * lead)) + padB <= lim - (vb - G.top(pgL) - T(pgL)) * W_DRIFT * 0.5;
          if (near) {
            const last = j === ls.length - 1;
            let room = lim - vb - (tlh - (L.bottom - L.top)) / 2 - boxDelta(ow, Y0(ow), Hh(ow), ls[0], ls[ls.length - 1]) - padB - edge;
            if (room <= LOSS_MAX + after && room >= -6) {
              const y0 = G.top(pgL) + T(pgL);
              room -= (rowAcc.pg === pgL ? rowAccLoss() : 0) + lineLoss(ow, z) * (j - seg0 + 1) / ls.length;
              for (const e of owners) { if (e === ow) break; if (Y0(e) + shift + cs >= y0 - 2) room -= lineLoss(e, z); }
            }
            const extra = extraOf(ow, tlh); // có phần giãn dòng thì không còn dung sai (Tập 8 trang 50: thiếu 0,01 px, Tập 6 trang 45: dư 0,2 px đã sang trang; dư 0,75 px thì ở lại)
            fits = last ? room - after >= -0.4 : room + extra >= (extra > 0.3 ? 0.3 : -EDGE_TOL * 1.05);
          }
          // whole: mọi dòng còn ở trang đầu của hàng đều sang trang sau (hàng nằm trong ô gộp dọc, Word đưa cả hàng sang trang)
          if (!(whole && pgL === pg0) && fits && vt <= lim) { acc.push([j, pgL, vb, lead]); continue; }
          if (wcOn && j > seg0) {
            let kk = j;
            if (seg0 === 0 && j === 1) kk = 0; // chỉ dòng đầu ở lại: cả đoạn sang trang
            else if (j === ls.length - 1) kk = j - seg0 >= 3 ? j - 1 : seg0 === 0 ? 0 : j; // chỉ dòng cuối sang trang: kéo thêm một dòng; đoạn 2 + 1 → cả đoạn
            if (kk < j) { j = kk; L = ls[j]; vt = L.top + shift + cs; vb = L.bottom + shift + cs; pgL = G.at(vt); lead = Math.max(0, (lhpx - (L.bottom - L.top)) / 2); }
          }
          commit(j); seg0 = j;
          const target = G.top(pgL + 1) + T(pgL + 1) + hdrH + padT;
          let d: number;
          if (sub) {
            d = target - vt; if (d <= 0.5) { newMax = Math.max(newMax, vb); continue; }
            pend.push({ op: { kind: 'trgap', row: sub, height: d, target, grp, cell, pg: pgL }, pg: pgL, ci }); pushed = true;
          } else if (j === 0 && !pushed) { // dòng đầu của đoạn: đẩy cả đoạn
            // trong ô bảng Word GIỮ khoảng cách trước của đoạn sang đầu phần nối ở trang sau (thân bài thì bỏ) – đo trên PDF Word:
            // "+ Đơn vị 2" (trước 6 pt) ở phần nối thấp hơn dòng nối của ô bên cạnh đúng 8 px
            // Khoảng cách giữa hai đoạn trong Word 2013+ = số lớn hơn của "sau" đoạn trên và "trước" đoạn dưới, phần "sau" thuộc về đoạn
            // trên: sang trang chỉ còn phần "trước" vượt quá "sau" của đoạn liền trên trong ô (đo PDF Word E-HSMT trang 7: đoạn 4 pt/4 pt
            // nằm sát đỉnh phần nối; các tập thiết kế 6 pt/0 thì giữ đủ 8 px)
            const pv = prevBlock(ow), aPrev = pv ? Math.max(0, parseFloat(getComputedStyle(pv).marginBottom) || 0) : 0;
            const m0 = mt(ow), tgt = target + Math.max(0, m0 - aPrev) + wOff; wOff = 0;
            const y = Y0(ow) + shift + cs; d = tgt - y;
            if (d <= 0.5) { newMax = Math.max(newMax, vb); continue; }
            pend.push({ op: { kind: 'push', el: ow, margin: mtEff(ow) + d, target: tgt, grp, cell, m0, pg: pgL }, pg: pgL, ci });
            pushed = true;
          } else {
            const pos = composingIn(ow) ? null : positionOfLine(ow, L.top, fr, z); // đang gõ bộ gõ: không chèn nút vào giữa chữ
            if (!pos) { newMax = Math.max(newMax, vb); continue; }
            // đỉnh HỘP DÒNG (theo cỡ chữ thật, trừ phần trình duyệt làm tròn vị trí chữ) sát đỉnh phần nối – chữ 14 trong đoạn mang cỡ 12 trước đây
            // cao hơn Word 1 px ngay từ đầu trang, tới cuối trang giữ thừa một dòng (E-HSMT trang 161). Dưới hàng tiêu đề lặp lại thì Word chừa thêm ~0,3 pt: giữ nguyên nửa khoảng giãn (Tập 1 trang 68)
            const tg = target + (ow.dataset.lr || (hdrH && tlh <= lhpx + 0.5) ? lead : Math.max(0, (tlh - (L.bottom - L.top)) / 2 - boxDelta(ow, Y0(ow), Hh(ow), ls[0], ls[ls.length - 1])));
            d = Math.max(0, tg - vt);
            pend.push({ op: { kind: 'gap', node: pos.node, offset: pos.offset, height: d, target: tg, grp, cell, pg: pgL }, pg: pgL, ci });
          }
          cs += d; pages.add(pgL);
          newMax = Math.max(newMax, vb + d); cellMax.set(cell, Math.max(cellMax.get(cell) ?? -Infinity, vb + d));
        }
        commit(Infinity);
      }
      if (spanCell) { [oldMax, newMax] = max0; cellMax.delete(cell); }
      if (cellLines && !cellFit) cellNoFit = true;
      if (pend.some((x) => x.ci === ci && x.pg === pg0)) {
        pieceB = Math.max(pieceB, cellBot);
        if (!whole && cellFit && !cs0 && (va === 'middle' || va === 'bottom')) vaCut.push({ ci, cell, bot: cellBot, mid: va === 'middle' });
      }
    });
    // Word chỉ ngắt hàng khi MỌI ô có chữ đều giữ lại được ít nhất một dòng ở trang trên (sau khi xét dòng mồ côi/góa): một ô phải
    // sang trang trọn vẹn thì cả hàng sang trang – không để số thứ tự/ô một dòng ở lại một mình (PDF Word Phụ lục 2 trang 2–3)
    if ((!anyFit || cellNoFit) && !force) { undoVa(); return false; }
    // mọi dòng của các ô đều còn vừa trang (hàng chỉ "tràn" theo ước lượng vị trí từ các hàng ngắt phía trên): giữ hàng tại chỗ,
    // không đẩy cả hàng sang trang sau – Word cũng để hàng chạy tiếp ngay dưới phần đuôi của hàng trước
    if (!pend.length) { undoVa(); return keepFit && anyFit; }
    rowCut = true;
    pend.sort((a, b) => a.pg - b.pg || a.ci - b.ci);
    for (const x of pend) ops.push(x.op);
    // Word căn giữa/căn dưới trong phần hàng THẬT SỰ ở lại trang (cao theo dòng cuối còn ở lại của ô bị ngắt), không theo cả khoảng trống
    // tới lề dưới: hàng để lại một dòng thì số thứ tự nằm ngang dòng đó (Tập 6 trang 24, hàng 19)
    // hàng có chiều cao tối thiểu: phần ở lại cũng cao ít nhất bằng đó (Tập 6 trang 45: 740 twip, hai dòng nằm giữa 49 px)
    if (isFinite(pieceB) && hminOf(row) > 0) pieceB = Math.max(pieceB, rowB0 - Hh(row) + hminOf(row));
    if (!whole && isFinite(pieceB)) for (const v of vaFit) {
      const room = Math.max(0, pieceB - v.top - v.ch), off = v.mid ? room / 2 : room;
      if (off + v.m1 < v.op.height) v.op.height = off > 0.3 ? off + v.m1 : 0;
    }
    // ô căn giữa/căn dưới mà chính nó cũng bị ngắt: phần ở lại vẫn căn trong phần hàng ở lại (Tập 2 trang 128: ô 3 dòng để lại 2 dòng cạnh ô để
    // lại 3 dòng thì chữ xuống nửa dòng); khoảng chèn đầu tiên của ô ngắn lại bấy nhiêu để phần nối giữ chỗ
    if (!whole && isFinite(pieceB)) for (const v of vaCut) {
      const off = (pieceB - v.bot) * (v.mid ? 0.5 : 1); if (off <= 0.3) continue;
      const op = pend.find((x) => x.ci === v.ci && x.pg === pg0)!.op;
      if (op.kind === 'gap' && op.height > off) op.height -= off; else if (op.kind === 'push' && op.margin > off) op.margin -= off; else continue;
      vpads.push({ kind: 'rpad', cell: v.cell, height: off, first: true, block: true }); // khối thường, không phải float: float rộng bằng ô lấn chỗ khối giữ chỗ của lề đối xứng
    }
    ops.push(...vpads.filter((v) => v.height > 0));
    for (const pg of pages) { bands.push({ grp, table: t, row, pg, hdr: hdrH > 0, whole: whole && pg === pg0 }); if (hdrH > 0) reps.push({ table: t, hdr, pg: pg + 1 }); }
    shift += Math.max(0, newMax - oldMax); // hàng cao thêm theo ô dời nhiều nhất
    // Word: phần nối của hàng có chiều cao tối thiểu (trHeight atLeast) cao ít nhất bằng chiều cao đó (đo PDF Word Tập 3/6:
    // phần nối một dòng cao đúng 390 twip tính từ viền hàng tiêu đề) – phần nối thấp hơn thì đệm thêm cuối ô cao nhất
    const hmin = hminOf(row) - +(row.dataset.hbw ?? 0);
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
  const minHNoSplit = (r: HTMLTableRowElement, room: number) => room < hminOf(r);
  const splitTable = (t: HTMLTableElement): boolean => {
    // hàng ẩn (tr.hidr, display:none) không có hộp: tọa độ 0 – không tham gia chia trang
    const rows = Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap') && !((r.classList.contains('hidr') || r.dataset.rv) && !r.getClientRects().length));
    if (!rows.length) return false;
    // hàng tiêu đề lặp lại: các hàng đầu bảng có mọi ô đánh dấu tiêu đề (w:tblHeader) hoặc nằm trong thead
    // (hàng không còn ô nào vì mọi ô gộp dọc từ hàng tiêu đề phía trên cũng thuộc khối tiêu đề – E-HSMT Chương V: tiêu đề 2 hàng gộp)
    let hn = 0; while (hn < rows.length && (rows[hn].parentElement?.tagName === 'THEAD' || ((hn > 0 || rows[hn].cells.length > 0) && Array.from(rows[hn].cells).every((c) => c.dataset.hdr === '1')))) hn++;
    if (hn >= rows.length) hn = 0;
    const hdr = rows.slice(0, hn);
    // không ngắt giữa các hàng tiêu đề. Ngay sau hàng tiêu đề thì Word cho ngắt (đề mục "giữ với đoạn sau" + hàng tiêu đề ở cuối
    // trang, trang sau lặp tiêu đề rồi tới hàng 1) – trừ khi bảng đã đứng đầu trang (trang chỉ có hàng tiêu đề)
    const atPageTop = (y: number) => { const pg = G.at(y); return y <= G.top(pg) + T(pg) + 1; };
    // Word 2013+: hàng dữ liệu đầu tiên không ở lại được trang này (không cho ngắt, hoặc cho ngắt nhưng không dòng nào vừa/đoạn 2–3 dòng
    // không cắt được) thì hàng tiêu đề lặp lại đi theo sang trang sau – không để hàng tiêu đề đứng một mình cuối trang (BC KTKT trang
    // 53–54: đề mục V.3 và hàng tiêu đề bảng sang trang cùng hàng 1)
    const okBefore = rows.map((_, i) => i > hn || i === 0 || (i === hn && !atPageTop(Y0(rows[0]) + shift) && !o.compat15));
    const covered = rows.map(() => false); // hàng nằm trong ô gộp dọc của hàng trên
    rows.forEach((r, ri) => Array.from(r.cells).forEach((c) => { for (let k = 1; k < (c.rowSpan || 1); k++) if (ri + k < rows.length) { okBefore[ri + k] = false; covered[ri + k] = true; } }));
    const spans = rows.map((r) => Array.from(r.cells).some((c) => (c.rowSpan || 1) > 1));
    // hàng "giữ với đoạn sau" (đoạn đầu của ô đầu đặt w:keepNext – hàng tên nhóm): đi cùng hàng kế tiếp, không đứng một mình cuối trang
    const keepRow = rows.map((r, i) => { if (i < hn) return false; const p = r.cells[0]?.querySelector<HTMLElement>('p, h1, h2, h3, h4, h5, h6, li'); return !!p && (p.dataset.keep === '1' || (/^H[1-6]$/.test(p.tagName) && p.dataset.keep !== '0')); });
    const splitOk = (ri: number) => ri >= hn && rows[ri].dataset.nosplit !== '1' && !spans[ri] && !covered[ri] && !composingIn(rows[ri]);
    const top0 = rows.map((r) => Y0(r)), hgt = rows.map((r) => Hh(r));
    const rowRefs = fnOn && t.querySelector('sup.fnref') ? rows.map((r) => { const x = fnOf(r); return x.length ? x : null; }) : null;
    const hdrH = hn ? hgt.slice(0, hn).reduce((a, b) => a + b, 0) : 0;
    // hàng MỚI đứng ngay dưới hàng tiêu đề lặp lại: Word tính thêm bề dày viền trên của hàng (0,5 pt = 0,67 px – đo PDF Word Tập 1, 3, 4, 7:
    // mọi trang như vậy cao hơn 0,7 px); phần còn lại của hàng bị ngắt (splitRow) thì không
    const topRule = (k: number) => {
      if (!hdrH) return 0;
      const w = Math.max(0, ...Array.from(rows[k].cells).map((c) => { const cs = getComputedStyle(c); return cs.borderTopStyle === 'none' ? 0 : parseFloat(cs.borderTopWidth) || 0; }));
      return w > 0 && w <= 1 ? 2 / 3 : w;
    };
    const pgT = G.at(top0[0] + shift);
    /* Ô gộp dọc căn giữa/căn dưới bắt đầu ở hàng trên và phủ hàng ri, mà hàng ri vừa sang trang sau (hoặc ngắt theo dòng): Word căn nội
       dung ô gộp trong PHẦN nằm ở trang trên (đo PDF Word Phụ lục 3 trang 134: "Quy định tại PSC/JOA" nằm giữa hàng II.1, phần ô ở
       trang sau để trống). Để nguyên thì chữ căn giữa cả ô trải hai trang – rơi đúng vào khoảng ngắt trang và biến mất. Ép căn trên
       (data-pgva) rồi đệm đầu ô như splitRow; cut = tọa độ ảo nơi phần trên kết thúc, s0 = độ dời trước khi hàng ri bị dời. */
    const spanVa = (ri: number, cut: number, s0: number) => {
      const cells: HTMLTableCellElement[] = [];
      for (let k = 0; k < ri; k++) for (const c of Array.from(rows[k].cells)) {
        if (k + (c.rowSpan || 1) - 1 < ri || c.dataset.pgva === '1') continue;
        const va = getComputedStyle(c).verticalAlign;
        if (va === 'middle' || va === 'bottom') { c.dataset.pgva = va === 'middle' ? '1' : '2'; cells.push(c); }
      }
      for (const c of cells) { // đo sau khi đã ép căn trên cho mọi ô (một lần dựng lại bố cục)
        const bottom = c.dataset.pgva === '2'; c.dataset.pgva = '1';
        const ccs = getComputedStyle(c);
        const padT = (parseFloat(ccs.paddingTop) || 0) + (parseFloat(ccs.borderTopWidth) || 0);
        const padB = (parseFloat(ccs.paddingBottom) || 0) + (parseFloat(ccs.borderBottomWidth) || 0) / 2;
        const owners = cellOwners(c);
        const cTop = Y0(c) + padT;
        let cBot = -Infinity;
        for (const ow of owners) cBot = Math.max(cBot, Y0(ow) + Hh(ow) + Math.max(0, parseFloat(getComputedStyle(ow).marginBottom) || 0));
        if (!owners.length) { const ls = linesOf(c, fr, z); if (ls.length) cBot = ls[ls.length - 1].bottom; }
        const avail = cut - (Y0(c) + s0) - padT - padB, ch = cBot - cTop;
        if (!isFinite(ch) || ch <= 0 || ch > avail) continue;
        const off = bottom ? avail - ch : (avail - ch) / 2;
        const m1 = owners.length ? Math.max(0, mt(owners[0])) : 0;
        const blk = listFirst(c);
        if (off > 0.3) ops.push({ kind: 'rpad', cell: c, height: blk ? off : off + m1, first: true, block: blk });
      }
    };
    /** hàng mở đầu ô gộp dọc: có ô thường để ngắt theo dòng, chữ của mọi ô gộp vừa phần trang còn lại (room) */
    const spanFits = (r: HTMLTableRowElement, room: number) => {
      const cs = Array.from(r.cells), big = cs.filter((c) => (c.rowSpan || 1) > 1);
      return big.length < cs.length && big.every((c) => {
        const ow = cellOwners(c), st = getComputedStyle(c), pad = (parseFloat(st.paddingTop) || 0) + (parseFloat(st.paddingBottom) || 0) + 2;
        if (!ow.length) return !c.textContent?.trim();
        const e = ow[ow.length - 1];
        return Y0(e) + Hh(e) - Y0(ow[0]) + pad <= room;
      });
    };
    const tried = new Set<number>(); // hàng đã buộc ngắt một lần: không ngắt lại (vòng lặp quay về hàng đó sẽ không bao giờ dừng)
    let rowAccAt = -1; rowAcc.pg = -1;
    for (let ri = 0; ri < rows.length; ri++) {
      const vt = top0[ri] + shift, vb = vt + hgt[ri];
      const pgR = G.at(vt);
      // số tham chiếu chú thích trong hàng: xét theo thứ tự đáy dòng chứa nó – còn chỗ cho chú thích thì thuộc trang này, hết thì trang sau
      const rr = rowRefs?.[ri];
      if (rr) {
        const rt = rows[ri].getBoundingClientRect().top;
        const at = rr.map((r) => ({ r, b: vt + (r.getBoundingClientRect().bottom - rt) / z })).sort((a, b) => a.b - b.b);
        for (const x of at) { if (x.b <= G.top(pgR) + G.h(pgR) - B(pgR) - fnNeed([x.r], pgR) + 0.5) fnPut(x.r, pgR); else fnPut(x.r, pgR + 1); }
      }
      if (rowAcc.pg !== pgR || ri === 0) {
        const f = ri > 0 ? Math.min(1, Math.max(0, (vt - G.top(pgR) - T(pgR) - hdrH) / (hgt[ri - 1] || 1))) : 0;
        rowAcc.pg = pgR; rowAcc.base = ri === 0 ? blocks.indexOf(t) : -1;
        rowAcc.rows = ri === 0 ? [] : hdr.map((r): [HTMLTableRowElement, number] => [r, 1]);
        if (f > 0.02) rowAcc.rows.push([rows[ri - 1], f]);
      } else if (rowAccAt !== ri) rowAcc.rows.push([rows[ri - 1], 1]);
      rowAccAt = ri;
      const lim = G.top(pgR) + G.h(pgR) - B(pgR);
      if (vb <= lim + (rows[ri].dataset.nosplit === '1' ? -0.6 : -(vb > lim - 3 && vb < lim + 1 ? rowAccLoss() + rowLoss(rows[ri]) : 0) - 0.3) && vt <= lim) continue; // hàng không cho ngắt: Word cần dư ~0,6 px (đo: dư 0,76 px còn ở lại – Tập 4 trang 61, Tập 5 trang 72; dư 0,45 px đã sang trang – Tập 3 trang 24)
      // hàng được phép ngắt qua trang (như Word mặc định): chia theo dòng trong ô
      // Word ngắt cả hàng MỞ ĐẦU một ô gộp dọc (tệp BCKTKT IDP trang 34–35: hàng 4.10 để lại ba dòng ở trang trên), miễn chữ của ô gộp nằm gọn
      // trong phần ở trang trên
      if (spans[ri] && ri >= hn && rows[ri].dataset.nosplit !== '1' && !composingIn(rows[ri]) && vt <= lim && !minHNoSplit(rows[ri], lim - vt) && spanFits(rows[ri], lim - vt)
        && splitRow(t, rows[ri], pgR, hdrH, hdr, false, true)) continue;
      if (splitOk(ri) && !minHNoSplit(rows[ri], lim - vt) && vt <= lim && splitRow(t, rows[ri], pgR, hdrH, hdr, false, true)) continue;
      // Word: ô gộp dọc KHÔNG giữ các hàng của nó trên cùng trang – hàng nằm dưới ô gộp vẫn ngắt như hàng thường (theo dòng trong ô
      // khi được phép, không thì cả hàng sang trang sau), ô gộp chạy tiếp qua trang (đo trên PDF Word tệp E-HSMT trang 76–78: ô
      // "Webform" gộp 26 hàng trải 3 trang). Không chèn được hàng đệm giữa các hàng của ô gộp (ô gộp sẽ thiếu một hàng) → dời chữ
      // từng ô của hàng sang trang sau (splitRow whole), mặt nạ che phần hàng còn lại ở cuối trang trước.
      // Trước đây lùi về hàng đầu nhóm rồi đẩy/ngắt lại hàng đó mỗi lần một hàng phía dưới tràn: nhóm cao hơn một trang thì lặp vô hạn.
      if (covered[ri] && ri >= hn) {
        const s0 = shift;
        const lineOk = !composingIn(rows[ri]) && !spans[ri] && rows[ri].dataset.nosplit !== '1' && !minHNoSplit(rows[ri], lim - vt) && vt <= lim;
        if (lineOk && splitRow(t, rows[ri], pgR, hdrH, hdr, false, true)) { if (rowCut) spanVa(ri, lim - 0.5, s0); continue; }
        const atTop = vt <= G.top(pgR) + T(pgR) + (pgR > pgT && hdrH ? hdrH + topRule(ri) : 0) + 1;
        if (atTop) { if (!composingIn(rows[ri])) { splitRow(t, rows[ri], pgR, hdrH, hdr, true); if (rowCut) spanVa(ri, lim - 0.5, s0); } } // đã ở đầu trang mà vẫn cao hơn trang: buộc ngắt theo dòng
        else if (!composingIn(rows[ri])) { splitRow(t, rows[ri], pgR, hdrH, hdr, true, false, true); if (rowCut) spanVa(ri, vt, s0); }
        continue;
      }
      let k = ri; while (k > 0 && !okBefore[k]) k--;
      if (k > hn && keepRow[k - 1]) { // chuỗi hàng giữ cùng nhau kéo tới đầu trang thì thôi giữ (như Word)
        let q = k; while (q > hn && (keepRow[q - 1] || !okBefore[q])) q--;
        const vq = top0[q] + shift;
        if (q > 0 && okBefore[q] && G.at(vq) === pgR && vq > G.top(pgR) + T(pgR) + (pgR > pgT && hdrH ? hdrH + topRule(q) : 0) + 1) k = q;
      }
      if (k === 0) {
        // bảng đã ở đầu trang mà hàng dữ liệu đầu tiên (không cho ngắt) vẫn cao hơn phần trang còn lại: không còn trang nào chứa vừa –
        // Word vẫn ngắt hàng theo dòng (trước đây trả về "không chia được" và chữ chạy xuyên qua khoảng giữa hai trang)
        if (ri >= hn && !composingIn(rows[ri]) && !tried.has(ri) && atPageTop(Math.min(top0[0], Y0(t)) + shift)) { tried.add(ri); if (splitRow(t, rows[ri], pgR, hdrH, hdr, true)) continue; }
        return false;
      }
      const vtk = top0[k] + shift; const pgk = G.at(vtk);
      if (vtk <= G.top(pgk) + T(pgk) + (pgk > pgT && hdrH ? hdrH + topRule(k) : 0) + 1) { // hàng đã ở đầu trang mà vẫn cao hơn trang
        // (như Word: hàng "không cho ngắt" mà cao hơn cả trang thì vẫn phải ngắt)
        // (hàng có ô gộp dọc cũng vậy – Word ngắt cả ô gộp qua trang)
        if (k >= hn && !covered[k] && !composingIn(rows[k]) && !tried.has(k)) { tried.add(k); if (splitRow(t, rows[k], pgk, hdrH, hdr)) { ri = k; continue; } }
        continue;
      }
      const target = G.top(pgk + 1) + T(pgk + 1) + hdrH + topRule(k);
      const height = target - vtk;
      if (height > 0.5) { ops.push({ kind: 'trgap', row: rows[k], height, target }); shift += height; if (hn) reps.push({ table: t, hdr, pg: pgk + 1 }); }
      if (rowRefs) for (let q = k; q <= ri; q++) rowRefs[q]?.forEach((r) => fnPut(r, pgk + 1)); // các hàng vừa sang trang sau: chú thích đi theo
      // hàng sang trang mới mà vẫn cao hơn cả trang (kể cả hàng "không cho ngắt", như Word): ngắt tiếp ngay tại chỗ mới
      if (hgt[k] > usable(pgk + 1) - hdrH + 0.5 && k >= hn && !covered[k] && !composingIn(rows[k])) splitRow(t, rows[k], pgk + 1, hdrH, hdr);
      ri = k;
    }
    return true;
  };
  /* Vùng nhiều cột dài hơn chỗ còn lại của trang: Word lấp hết các cột của trang này rồi sang trang sau. Khoảng sang trang là khối trải hết
     các cột (column-span) đặt trước dòng đầu trang sau – trình duyệt tự chia phần trên và phần dưới thành hai đợt cột cân nhau, không dời nút nào.
     Ghi DOM ngay lúc lập kế hoạch (mọi khối sau đo trực tiếp nên không cộng vào shift). false = không còn chỗ cho dòng nào */
  const splitCols = (el: HTMLElement, y0: number, pg0: number): boolean => {
    const cs = getComputedStyle(el), n = Math.max(1, parseInt(cs.columnCount, 10) || 1), cg = parseFloat(cs.columnGap) || 0;
    type CL = { b: HTMLElement; q: number; n: number; node: Node | null; off: number; h: number };
    /** các dòng của vùng theo thứ tự đọc (cột 1 từ trên xuống, rồi cột 2…), từ sau khoảng sang trang cuối cùng */
    const flowLines = (after: HTMLElement | null): CL[] => {
      const out: CL[] = [], r = rng(3), er = el.getBoundingClientRect(), pitch = (er.width / z + cg) / n;
      const atom = 'table, .chart, .kobj, .brk';
      const owners = Array.from(el.querySelectorAll<HTMLElement>(`${BLOCK_OWNER}, table, .brk`)).filter((b) => !b.parentElement?.closest('table, .wsh') && !(b.matches(BLOCK_OWNER) && b.querySelector(':scope > p, :scope > h1, :scope > h2, :scope > h3')));
      for (const b of owners) {
        if (after && !(after.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) && !b.contains(after)) continue;
        const bs = getComputedStyle(b), mb = parseFloat(bs.marginBottom) || 0, lh = parseFloat(bs.lineHeight) || 0;
        if (b.matches(atom)) { const h = Hh(b); if (h > 0) out.push({ b, q: 0, n: 1, node: null, off: 0, h: h + mb }); continue; }
        const ls: CL[] = []; let col = -1, top = 0, bot = 0;
        const w = document.createTreeWalker(b, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, { acceptNode: (x) => (x.nodeType === 1 ? ((x as Element).matches('.pg-gap, [data-anc], ul, ol, table') ? NodeFilter.FILTER_REJECT : (x as Element).matches(`${INLINE_OBJ}, br`) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP) : NodeFilter.FILTER_ACCEPT) });
        for (let t = w.nextNode(); t; t = w.nextNode()) {
          if (after && !(after.compareDocumentPosition(t) & Node.DOCUMENT_POSITION_FOLLOWING)) continue;
          if (t.nodeType === 3) r.selectNodeContents(t); else r.selectNode(t);
          const rcs = Array.from(r.getClientRects()).filter((x) => x.height >= 1); let from = 0;
          for (const x of rcs) {
            const tp = x.top / z, bt = x.bottom / z, cc = Math.max(0, Math.min(n - 1, Math.floor(((x.left - er.left) / z + 1) / pitch)));
            if (ls.length && cc === col && tp < bot - 2 && bt > top + 2) { bot = Math.max(bot, bt); top = Math.min(top, tp); const L = ls[ls.length - 1]; L.h = Math.max(L.h, bot - top); continue; }
            // dòng mới: vị trí ký tự đầu dòng trong nút chữ
            let off = 0;
            if (t.nodeType === 3 && x !== rcs[0]) {
              let lo = from, hi = (t as Text).data.length; const rk = (i: number) => { r.setStart(t!, i); r.setEnd(t!, i + 1); const k = r.getClientRects(); return k[k.length - 1]; };
              const past = (i: number) => { const k = rk(i); if (!k || !k.height) return false; const kc = Math.floor(((k.left - er.left) / z + 1) / pitch); return kc > cc || (kc === cc && k.top / z >= tp - 1); };
              while (lo < hi) { const m = (lo + hi) >> 1; if (past(m)) hi = m; else lo = m + 1; }
              off = lo; from = lo;
            }
            col = cc; top = tp; bot = bt;
            ls.push({ b, q: ls.length, n: 0, node: t, off, h: Math.max(lh, bt - tp) });
          }
        }
        if (!ls.length) { const h = Hh(b); if (h > 0) ls.push({ b, q: 0, n: 1, node: null, off: 0, h }); else continue; }
        ls.forEach((L) => { L.n = ls.length; }); ls[ls.length - 1].h += mb;
        out.push(...ls);
      }
      return out;
    };
    let after: HTMLElement | null = null, top = y0, pg = pg0, done = false;
    for (let g = 0; g < 400; g++) {
      const room = G.top(pg) + G.h(pg) - B(pg) - top; fr = flow.getBoundingClientRect();
      const bottom = Y0(el) + Hh(el) + shift;
      if (bottom <= top + room + 0.5) return true;
      const ls = flowLines(after); if (!ls.length) return done;
      let c = 0, h = 0, k = -1;
      for (let i = 0; i < ls.length; i++) { const mb = ls[i].q === ls[i].n - 1 ? parseFloat(getComputedStyle(ls[i].b).marginBottom) || 0 : 0; if (h + ls[i].h - mb > room + 0.5 && h > 0) { c++; h = 0; if (c >= n) { k = i; break; } } h += ls[i].h; }
      if (k < 0) k = ls.length - 1;
      let gap: HTMLElement | null = null;
      for (let tries = 0; tries < 12; tries++) {
        // dòng mồ côi/góa như đoạn thường
        let L = ls[k]; const cont = after && L.b.contains(after);
        if (L.b.dataset.wc !== '0') { if (L.q === 1 && !cont) { k--; L = ls[k]; } else if (L.q === L.n - 1 && L.q >= 3) { k--; L = ls[k]; } }
        while (k > 0 && ls[k].q === 0 && isHeading(ls[k - 1].b)) k -= ls[k - 1].q + 1;
        if (k <= 0) { if (!done && !gap) return false; k = Math.min(1, ls.length - 1); }
        L = ls[k];
        gap = document.createElement(L.q === 0 ? 'div' : 'span'); gap.className = 'pg-gap'; gap.contentEditable = 'false'; gap.setAttribute('aria-hidden', 'true');
        gap.style.cssText = 'display:block;column-span:all;height:1px;pointer-events:none';
        if (L.q === 0) { let b: HTMLElement = L.b; while (b.parentElement !== el && b.parentElement!.firstElementChild === b) b = b.parentElement!; b.parentElement!.insertBefore(gap, b); }
        else if (L.off > 0 && L.node!.nodeType === 3) { const rest = (L.node as Text).splitText(Math.min(L.off, (L.node as Text).data.length)); rest.parentNode!.insertBefore(gap, rest); }
        else L.node!.parentNode!.insertBefore(gap, L.node!);
        fr = flow.getBoundingClientRect();
        if (Y0(gap) + shift - top <= room + 1) break;
        // cân cột cao hơn dự tính: bớt một dòng rồi thử lại (đo lại vì nút chữ vừa tách)
        const want = k - 1; const par = gap.parentElement!; gap.remove(); par.normalize(); gap = null; ls.splice(0, ls.length, ...flowLines(after)); k = Math.min(want, ls.length - 1); if (k <= 0) return done;
      }
      if (!gap) return done;
      const to = G.top(pg + 1) + T(pg + 1);
      gap.style.height = Math.max(0, to - (Y0(gap) + shift)).toFixed(2) + 'px';
      after = gap; top = to; pg++; done = true;
    }
    return done;
  };
  /** đáy thấp nhất (so với mép trên khối) của các đối tượng neo bao chữ trong khối: float vuông/khít/xuyên, khối Trên và dưới */
  const objBottom = (el: HTMLElement): number => {
    if (el.tagName === 'TABLE' || el.classList.contains('brk') || el.classList.contains('cols')) return 0;
    let b = 0; const top = Y0(el);
    // ảnh đặt bao chữ ngay trong P.Office (chưa lưu, chưa có data-anc) cũng tính như ảnh neo đọc từ tệp
    el.querySelectorAll<HTMLElement>('[data-wrap]:not(table)').forEach((o) => {
      const w = o.dataset.wrap; if (!w || w === 'front' || w === 'behind' || o.parentElement?.closest('.wsh, table')) return;
      const r = natRect(o, z); if (!r.height) return;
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
    if (atTop || i === 0 || composingIn(el) || composingIn(blocks[i - 1]) || tbUndo.has(el) || !/^(P|LI|H[1-6])$/.test(el.tagName)) return 0;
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
    const pr = natRect(first, z); const pcs = getComputedStyle(first);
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
  // Phần đầu TRỐNG của một đoạn bắt đầu bằng dấu ngắt trang (<w:p><w:br type="page"/>chữ…): Word không cần chỗ cho nó – hết chỗ ở cuối
  // trang thì dấu ngắt vẫn thuộc trang đó, không đẩy sang trang sau thành một trang trắng (E-HSMT trang 112 → 113 "Mẫu số 10B")
  const preBrk = (k: number) => {
    const e = blocks[k], nx = blocks[k + 1];
    if (!e || !nx?.classList.contains('brk') || nx.dataset.brk !== 'page' || !/^(P|H[1-6])$/.test(e.tagName)) return false;
    const a = e.dataset.ox, b = nx.dataset.ox;
    if (!a || !b || !a.includes(':') || a.split(':')[0] !== b.split(':')[0]) return false;
    return !e.textContent && !e.querySelector('img,svg,canvas,table,.kobj,.eq,.wsh');
  };
  let guard = 0;
  const sideRef: { p: { el: HTMLElement; sh: number; to: number } | null } = { p: null }; // bảng bao chữ vừa đẩy sang trang
  const retried = new Set<HTMLElement>();
  // chia lại từng phần: khối ẩn hoặc dấu ngắt đứng đầu đoạn cần chia hỏi vị trí của khối ngay trên nó. Thiếu thì phép cộng ra NaN và phần
  // sau mất hết khoảng chia trang (Tập 3: cập nhật mục lục sau khi thêm đề mục, 124 trang còn 95)
  if (i0 > 0) { let k = i0 - 1; while (k > 0 && isHidden(blocks[k])) k--; vTop[i0 - 1] = isHidden(blocks[k]) ? 0 : Y0(blocks[k]); }
  for (let i = i0; i < blocks.length; i++) if (blocks[i].dataset.flc) delete blocks[i].dataset.flc;
  for (let i = i0; i < blocks.length && guard++ < 5000 + blocks.length * 3; i++) {
    const el = blocks[i];
    prep(i); sync();
    // khối ẩn (display:none) không có tọa độ: bỏ qua. Trước đây vẫn xét với tọa độ 0 → "trang −1", bị đẩy hàng chục nghìn px và kéo
    // cả phần sau chồng lên phần trước (E-HSMT: đoạn ẩn sau "Mẫu số 09A", mất 28 trang)
    if (isHidden(el) && !el.classList.contains('brk')) { vTop[i] = i > 0 ? vTop[i - 1] : 0; continue; }
    // Word: bảng bao chữ neo vào đoạn ngay sau nó – bảng sang trang thì đoạn đó sang theo. Lề trên của bảng nổi không đẩy các khối
    // phía sau (CSS float) nên đoạn sau phải tự đẩy tới cùng đầu trang, không cộng độ dời của bảng
    if (sideRef.p && el !== sideRef.p.el) {
      const to = sideRef.p.to; shift = sideRef.p.sh; sideRef.p = null;
      const y0 = Y0(el) + shift;
      if (!el.classList.contains('brk') && y0 < to - 1) { planPush(el, y0, to); vTop[i] = to; }
    }
    const y = Y0(el) + shift;
    vTop[i] = y;
    if (el.dataset.fry === 'v' && isFrame(el)) { vTop[i] = y - (parseFloat(el.style.getPropertyValue('--fy')) || 0); continue; } // khung đặt theo lề, mép trang: đứng yên trên trang của đoạn neo
    const pg = G.at(y);
    const pageTop = G.top(pg);
    const limit = pageTop + G.h(pg) - B(pg);
    const brk = el.dataset.brk;
    if (brk === 'sec-cont' && el.classList.contains('brk')) startSec(pg + 1, (secIdx.get(el) ?? 0) + 1); // section liền: khổ mới từ trang sau
    if (el.classList.contains('brk') && brk && brk !== 'sec-cont' && brk !== 'col') {
      // dấu ngắt thuộc trang của phần đầu đoạn chứa nó (phần đầu trống có thể tràn qua lề dưới – xem preBrk)
      let target = (i > 0 && preBrk(i - 1) ? Math.min(pg, G.at(vTop[i - 1])) : pg) + 1;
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
      let next = blocks[i + 1];
      for (let j = i + 1; next && isHidden(next) && !next.classList.contains('brk'); ) next = blocks[++j]; // khối ẩn không có tọa độ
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
    if (!pbb && preBrk(i)) continue;
    const inGap = y > pageTop + G.h(pg) - B(pg);
    const pushWhole = () => {
      const prev = blocks[i - 1];
      const target = G.top(pg + 1) + T(pg + 1);
      tbUndo.get(el)?.(); tbUndo.delete(el); // đoạn sang trang: bỏ cách dựng "ảnh Trên và dưới đẩy dòng cuối đoạn trước"

      if (!pbb && prev && isHeading(prev) && G.at(vTop[i - 1]) === pg && vTop[i - 1] > pageTop + T(pg) + 1) {
        // chuỗi đoạn "đi cùng đoạn sau" liền nhau (đề mục II → mục 1 → dòng dẫn): Word đưa cả chuỗi sang trang sau
        let k = i - 1;
        // chuỗi kéo tới tận đầu trang: đẩy cũng không đủ chỗ cho cả chuỗi – Word bỏ qua "giữ với đoạn sau", ngắt như thường (trước đây tệp
        // mà mọi đoạn đều bật dấu này thì đoạn nào ở cuối trang cũng bị cắt đôi, thừa trang)
        let q = k; while (q > 0 && G.at(vTop[q]) === pg && vTop[q] > pageTop + T(pg) + 1 && (isHidden(blocks[q - 1]) || (isHeading(blocks[q - 1]) && !blocks[q - 1].classList.contains('brk')))) q--;
        if (q < i - 1 && !isHidden(blocks[q]) && G.at(vTop[q]) === pg && vTop[q] <= pageTop + T(pg) + 1) { planPush(el, y, target); return; }
        /* Đoạn nhiều dòng có "Giữ với đoạn sau": Word chỉ cần dòng CUỐI của nó (hai dòng cuối khi bật kiểm soát dòng mồ côi) sang cùng
           trang với khối sau, các dòng trên ở lại – đề mục phía trên cũng ở lại (Tập 6, 7 trang 7: đề mục 2.3 và 4/5 dòng của đoạn dẫn
           nằm cuối trang 7, dòng "…như sau:" sang trang 8 cùng hình) */
        const cutTail = (b: HTMLElement): boolean => {
          if (b.tagName !== 'P' || b.dataset.kl === '1' || isHidden(b) || !splittable(b)) return false;
          const ls = linesOf(b, fr, z), c = b.dataset.wc !== '0' ? (ls.length >= 4 ? ls.length - 2 : 0) : ls.length - 1;
          return c > 0 && G.at(ls[c].top + shift) === pg && planSplit(b, ls, c);
        };
        while (k > 0 && isHidden(blocks[k])) k--;
        if (cutTail(blocks[k])) return;
        k = i - 1;
        // khối ẩn (display:none) không có tọa độ thật – đi xuyên qua, không xét vị trí
        while (k > 0 && isHeading(blocks[k - 1]) && !blocks[k - 1].classList.contains('brk') && (isHidden(blocks[k - 1]) || (G.at(vTop[k - 1]) === pg && vTop[k - 1] > pageTop + T(pg) + 1))) {
          if (cutTail(blocks[k - 1])) return;
          k--;
        }
        while (k < i - 1 && isHidden(blocks[k])) k++; // khối đầu chuỗi phải là khối thật (đẩy khối ẩn không dời gì)
        planPush(blocks[k], vTop[k], target); return;
      }
      if (isSideFloat(el) && sideRef.p?.el !== el) sideRef.p = { el, sh: shift, to: target };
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
    const refs = fnOf(el);
    // khối có số tham chiếu chú thích: vừa trang khi còn chỗ cho cả các chú thích của nó (limit đã trừ chú thích của các khối trước)
    const room = limit - (refs.length ? fnNeed(refs, pg) : 0) - y - h;
    // khối vừa khít cuối trang: xét lại dòng cuối theo chiều cao đúng của Word (xem exactRoom)
    const tight = () => {
      if (room > 2 || !splittable(el)) return false;
      const own = /^(UL|OL)$/.test(el.tagName) ? Array.from(el.querySelectorAll<HTMLElement>('li')).pop() ?? el : el, ls = linesOf(own, fr, z);
      const ex = ls.length ? exactRoom(i, el, own, ls, ls.map(() => 0), ls.length - 1, room + y + h, pg) : null;
      return ex !== null && ex < -EDGE_TOL;
    };
    // trang có chú thích: dòng cuối đoạn còn phải chừa phần giãn dòng và khoảng cách sau đoạn (lastFits)
    const fnTight = () => {
      if (!fnOn || room > 26 || !fnRes(pg) || !splittable(el) || !/^(P|H[1-6])$/.test(el.tagName)) return false;
      const ls = linesOf(el, fr, z);
      return ls.length > 0 && lastFits(i, el, el, ls[0], ls[ls.length - 1], room + y + h, pg) === false;
    };
    const overflows = room < -0.5 || tight() || fnTight();
    if (!overflows) { for (const r of refs) fnPut(r, pg); continue; }
    if (!splittable(el)) {
      if (el.tagName === 'TABLE') {
        if (splitTable(el as HTMLTableElement)) {
          // bảng "chữ bao quanh" chia qua nhiều trang: đoạn sau nằm DƯỚI bảng. Chữ bên cạnh không tự ngắt theo các khoảng trống trong bảng –
          // chạy xuyên qua khe giữa hai trang rồi chừa một mảng trống (thử trên Tập 6)
          if (isSideFloat(el)) { const nx = blocks.slice(i + 1, i + 40).find((b) => !isHidden(b)); if (nx) nx.dataset.flc = '1'; sideRef.p = null; }
          continue;
        }
        // hàng đầu không vừa chỗ còn lại của trang: cả bảng sang trang sau rồi xét lại để chia tiếp theo hàng
        if (!atTop) { pushWhole(); if (!retried.has(el)) { retried.add(el); i--; } }
        continue;
      }
      if (el.classList.contains('cols') && !composingIn(el)) {
        const ok = splitCols(el, y, pg); fr = flow.getBoundingClientRect();
        if (ok) continue;
        if (!atTop) { pushWhole(); if (!retried.has(el)) { retried.add(el); i--; } }
        continue;
      }
      if (composingIn(el) && /^(P|LI|H[1-6]|UL|OL)$/.test(el.tagName) && room + h > 40) continue; // đang gõ giữa đoạn vắt trang: gõ xong từ mới ngắt dòng, không đẩy cả đoạn đi rồi kéo về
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
    const items = /^(UL|OL)$/.test(el.tagName) ? Array.from(el.querySelectorAll<HTMLElement>('li')).map((li) => ({ li, top: Y0(li), h: li.getBoundingClientRect().height })).filter((x) => x.h > 0).sort((a, b) => a.top - b.top) : [];
    const pid = lines.map((L) => { let n = -1; for (let q = 0; q < items.length && items[q].top <= L.top + 2; q++) n = q; return n; });
    let elTop = y; // mép trên ảo của khối: chỉ dời khi đẩy cả khối (khoảng trống bên trong khối không dời mép trên)
    const pushBlock = () => { const before = shift; pushWhole(); elTop += shift - before; return shift !== before; };
    // số tham chiếu chú thích theo từng dòng của khối
    let lineRefs: (HTMLElement[] | undefined)[] | null = null;
    if (refs.length) {
      lineRefs = [];
      for (const r of refs) {
        const rc = r.getBoundingClientRect(); const mid = ((rc.top + rc.bottom) / 2 - fr.top) / z;
        let q = lines.findIndex((L) => mid >= L.top - 1 && mid <= L.bottom + 1);
        if (q < 0) q = lines.findIndex((L) => L.bottom >= mid); if (q < 0) q = lines.length - 1;
        (lineRefs[q] ??= []).push(r);
      }
    }
    let guard2 = 0, j = 0;
    while (j < lines.length && guard2++ < lines.length * 3 + 50) { // khối dài (mục lục, đoạn nhiều trang) có thể hơn 200 dòng
      const L = lines[j];
      const vt = L.top + shift, vb0 = L.bottom + shift;
      // chính xác: hộp dòng cao đúng lhx (chân chữ ở 0,8 chiều cao dòng) – dòng ở lại khi ĐÁY HỘP DÒNG không quá lề dưới (đo trên PDF Word
      // tệp BCĐXCT trang 10: dòng còn vừa 0,3 px theo đáy nét chữ vẫn bị Word đẩy sang trang sau)
      const vb = !(lhx > 0 && L.bottom - L.top < lhx) ? vb0 : Math.max(vb0, (vt + vb0) / 2 + lhx / 2);
      const pgL = G.at(vt);
      // dòng có số tham chiếu chú thích: phải còn chỗ cho cả chú thích ở chân trang, không thì dòng (cùng chú thích) sang trang sau
      const lr = lineRefs?.[j];
      const lim = G.top(pgL) + G.h(pgL) - B(pgL) - (lr ? fnNeed(lr, pgL) : 0);
      // Word: dòng ở lại trang khi đáy nét chữ (đáy hộp dòng của Word – phần giãn dòng nằm phía trên chữ) không quá lề dưới
      const ex = exactRoom(i, el, items[pid[j]]?.li ?? el, lines, pid, j, lim, pgL);
      const lf = j === pid.lastIndexOf(pid[j]) ? lastFits(i, el, items[pid[j]]?.li ?? el, lines[pid.indexOf(pid[j])], L, lim, pgL) : null;
      if (lf ?? (ex === null ? !(vb > lim + 0.01 || vt > lim) : ex >= -EDGE_TOL)) { if (lr) for (const r of lr) fnPut(r, pgL); j++; continue; }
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
      if (lineRefs) for (let q = kk; q <= Math.max(k, kk); q++) lineRefs[q]?.forEach((r) => fnPut(r, G.at(lines[q].top + shift))); // dòng vừa sang trang: chú thích đi theo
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
      const node = op.node;
      // dòng trống (dấu xuống dòng liền nhau) không tránh khối nổi → khoảng sang trang trước nó phải là khối thường
      gap.style.cssText = node.nodeName === 'BR' ? `display:block;height:${op.height.toFixed(2)}px;pointer-events:none` : `float:left;width:100%;height:${op.height.toFixed(2)}px;clear:both;pointer-events:none`;
      if (op.offset <= 0 || node.nodeType !== 3) {
        // đầu một khúc định dạng: đặt khoảng trống TRƯỚC thẻ định dạng. Khối nổi là con đầu của thẻ thì WebKit kéo cả chữ đứng trước thẻ
        // xuống dưới khoảng trống rồi chừa thêm một khoảng nữa (Mac: "vận [khoảng trống] hành cụm GPU" giữa trang)
        let at: Node = node;
        while (!at.previousSibling && at.parentElement?.matches('span, b, i, u, s, em, strong, a, ins, del, mark, font')) at = at.parentElement;
        at.parentNode?.insertBefore(gap, at);
      }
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
      gap.style.cssText = op.block ? `display:block;height:${op.height.toFixed(2)}px;pointer-events:none` : `float:left;width:100%;height:${op.height.toFixed(2)}px;clear:both;pointer-events:none`;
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
    const take = (rcs: DOMRect[], s: number): boolean => { // s: độ dời chữ trong dòng của nút (về vị trí tự nhiên)
      for (const rc of rcs) {
        const y = (rc.top - fr.top) / z - s, yb = (rc.bottom - fr.top) / z - s;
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
        // chữ ẩn (display:none) không có khung: bỏ qua – lấy khung rỗng (0,0) của thẻ cha thì "đỉnh dòng" thành số âm, khoảng trống
        // chia trang bị nới thêm hàng trăm trang (E-HSMT: ô có dấu "(" ẩn ngay sau dòng bị ngắt)
        if (!rcs.length && t.parentElement) { if (!t.parentElement.getClientRects().length) continue; rcs = [t.parentElement.getBoundingClientRect()]; }
        if (take(rcs, shOf(t))) break;
        continue;
      }
      const e = n as HTMLElement;
      if (e.dataset.anc !== undefined && FLOAT_WRAP.test(e.dataset.wrap ?? '')) continue;
      if (e.classList.contains('pg-gap')) break; // khoảng trống chia trang kế tiếp: dòng này đã hết
      if (e.closest('.wsh')) continue;
      if (e.matches(INLINE_OBJ) && take([e.getBoundingClientRect()], shOf(e))) break;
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
    if (!last) return Y0(c);
    return (natRect(last, z).bottom - fr.top) / z + (parseFloat(getComputedStyle(last).marginBottom) || 0);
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
    const g = op.kind === 'gap' || op.kind === 'push' || op.kind === 'trgap' ? op.grp : undefined;
    if ((g ?? 0) !== gid) { endGroup(); if (g) { gid = g; gBase = cum; gMax = -Infinity; } }
    let d = 0;
    if (op.kind === 'gap') { if (!op.gap) continue; const t = topAfter(op.gap); if (t === null) continue; d = op.target - t; }
    else if (op.kind === 'push') d = op.target - Y0(op.el);
    else if (op.kind === 'trgap') { if (!op.gap) continue; d = op.target - Y0(op.row); }
    else if (op.kind === 'rpad' || op.kind === 'tbq') continue;
    else if (op.next) d = op.goal - Y0(op.next);
    if (g && (op.kind === 'gap' || op.kind === 'push' || op.kind === 'trgap') && op.cell) {
      if (!gRow) gRow = op.cell.parentElement as HTMLTableRowElement;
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
    if (fnOn && cvs) for (const r of fnRefs) { const i = fnBlk.get(r), pg = fnOld.get(r); if (i !== undefined && i >= cvs.i && pg !== undefined && !fnPg.has(r)) fnPut(r, pg + cvs.d); }
    if (fnOn || fnOld.size) FN_PG.set(ed, fnPg);
    if (cvs) { const top = starts.length ? starts[starts.length - 1].sec : 0; starts = starts.concat(oldStarts.filter((x) => x.sec > top).map((x) => ({ pg: x.pg + cvs.d, sec: x.sec }))); G = pageGeo(o, starts); }
    const start = new Map<HTMLElement, number>();
    blocks.forEach((b, i) => {
      if (!b.isConnected || !startsPage(b, blocks[i - 1])) return;
      const y = Y0(b), k = G.at(y);
      const off = y - (G.top(k) + T(k));
      if (Math.abs(off) < 1.5 || (b.dataset.pbb === '1' && off > 0 && off < 80)) start.set(b, k); // đoạn "ngắt trang trước": cách đầu trang một khoảng trước đoạn
    });
    const lb = lastShown();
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
  const last = lastShown();
  const end = last ? Y0(last) + Hh(last) : 0;
  restoreSel(ed, sel);
  const dbgW = window as unknown as { __pgRuns?: unknown[] };
  if (dbgW.__pgRuns) dbgW.__pgRuns.push({ incr, i0, fi, fiMax, conv, n: blocks.length, roots: roots ? roots.length : -1 });
  if ((window as unknown as { __pgDebug?: boolean }).__pgDebug) (window as unknown as { __pgLast?: unknown }).__pgLast = { vTop, ops: ops.map((op) => ({ ...op, node: undefined, el: op.kind === 'gap' ? undefined : op.kind === 'trgap' ? 'TR' : op.kind === 'rpad' ? 'TD' : op.el.tagName, text: op.kind === 'gap' ? (op.node.textContent ?? '').slice(op.offset, op.offset + 20) : '' })), fixes: fixes.map((f) => ({ kind: f.op.kind, d: f.d })) };
  return Math.max(1, G.at(Math.max(0, end - 1)) + 1);
}

/** Tọa độ đáy các dòng chữ (đánh số dòng; all = mọi khối lá kể cả trong bảng, đoạn trống – để kẻ lưới theo dòng) */
const LEAF_SEL = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, .toc-row, td, th';
export function lineTops(flow: HTMLElement, ed: HTMLElement, all = false, zoom?: number): number[] {
  const fr = flow.getBoundingClientRect();
  const z = exactZoom(fr.height / (flow.offsetHeight || 1) || 1, zoom);
  const out: number[] = [];
  const blocks = all
    ? Array.from(ed.querySelectorAll<HTMLElement>(LEAF_SEL)).filter((b) => !b.querySelector(LEAF_SEL) && !b.closest('.obj-layer, .pg-gap, .footnotes, .wsh'))
    : ed.querySelectorAll(':scope > p, :scope > h1, :scope > h2, :scope > h3, :scope > h4, :scope > h5, :scope > h6, :scope > ul > li, :scope > ol > li, :scope > .cols > p');
  const r = rng(3);
  blocks.forEach((b) => {
    r.selectNodeContents(b);
    let rects = Array.from(r.getClientRects()).filter((rc) => rc.height >= 2).sort((a, c) => a.top - c.top);
    if (b.classList.contains('dropcap') && rects.length > 1) { const m = Math.min(...rects.map((x) => x.height)); rects = rects.filter((x) => x.height < m * 1.8); } // chữ hoa lớn đầu đoạn cao mấy dòng: không gộp các dòng cạnh nó thành một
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
/** nhãn dấu ngắt theo ngôn ngữ giao diện (chỉ hiện trên màn hình, tệp lưu dùng data-brk) */
export const brkLabel = (kind: string) => t(BREAK_LABEL[kind] ?? 'Ngắt');
/** Tách khối chứa con trỏ và chèn dấu ngắt vào giữa, luôn ở cấp cao nhất */
/** Chèn dấu ngắt tại con trỏ; trả về phần tử dấu ngắt (false nếu không chèn được) */
/** Danh sách vừa bị ngắt đôi (trước = a, sau = b): bỏ mục rỗng còn sót hai bên chỗ ngắt, phần sau đánh số tiếp phần trước ở mọi cấp.
    Trả về khối đứng trước dấu ngắt (danh sách, hoặc đoạn trống khi ngắt ở đầu danh sách). */
function splitList(a: HTMLElement, b: HTMLElement): HTMLElement {
  const bare = (li: Element) => !Array.from(li.childNodes).some((n) => (n.nodeType === 1 ? !/^(OL|UL|BR)$/.test((n as Element).tagName) && !(n as Element).matches('.pg-gap') && ((n as Element).matches('img, svg, table, .eq, .kobj, .fld, .tabst') || !!(n as Element).querySelector('img, svg, table, .eq, .kobj, .fld') || !!(n.textContent ?? '').trim()) : !!(n.textContent ?? '').replace(/\u200b/g, '').trim()));
  const isList = (e: Element | null | undefined): e is HTMLElement => !!e && /^(OL|UL)$/.test(e.tagName);
  // mục rỗng ở cuối phần trước (con trỏ đứng đầu mục)
  const chain: HTMLElement[] = []; for (let l: HTMLElement | null = a; l;) { chain.push(l); const k: Element | null = l.lastElementChild, kk: Element | null = k?.lastElementChild ?? null; l = isList(k) ? k : isList(kk) ? kk : null; }
  const cnt = (l: HTMLElement) => Array.from(l.children).filter((x) => x.tagName === 'LI').length;
  let atStart = false;
  const left = chain[chain.length - 1].lastElementChild;
  if (left?.tagName === 'LI' && bare(left) && !left.querySelector('ol, ul')) { atStart = true; left.remove(); }
  const base = (l: HTMLElement) => { const v = l.style.getPropertyValue('--start'); return v !== '' ? +v : (parseInt(l.getAttribute('start') ?? '1', 10) || 1) - 1; };
  const nums = chain.map((l) => (l.tagName === 'OL' ? base(l) + cnt(l) + 1 : 0));
  // phần sau: mục cha chỉ là vỏ của danh sách con thì bỏ vỏ; đặt số bắt đầu cho từng cấp
  let l: HTMLElement | null = b, d = 0;
  while (l) {
    l.removeAttribute('id'); l.removeAttribute('data-ox');
    const f: Element | null = l.firstElementChild, sub: Element | null | undefined = f?.tagName === 'LI' ? f.firstElementChild : f;
    const shell = d < chain.length - 1 && f?.tagName === 'LI' && bare(f) && isList(sub);
    if (shell) f!.replaceWith(...Array.from(f!.children));
    if (l.tagName === 'OL' && nums[d]) {
      if (d === 0) { l.dataset.cont = 'all'; }
      l.setAttribute('start', String(nums[d])); l.style.setProperty('--start', String(nums[d] - 1));
    }
    l = d < chain.length - 1 && isList(l.firstElementChild) ? l.firstElementChild : null; d++;
  }
  for (let i = chain.length - 1; i > 0; i--) if (!cnt(chain[i]) && !chain[i].querySelector('li')) chain[i].remove();
  if (atStart && !a.querySelector('li')) { // ngắt ở ngay đầu danh sách: phần trước không còn mục nào, danh sách giữ nguyên số bắt đầu
    if (b.tagName === 'OL') { if (a.dataset.cont !== undefined) b.dataset.cont = a.dataset.cont; else delete b.dataset.cont; }
    const p = document.createElement('p'); p.innerHTML = '<br>'; a.replaceWith(p); return p;
  }
  return a;
}
export function insertBreak(ed: HTMLElement, kind: string): HTMLElement | false {
  const s = window.getSelection();
  if (!s || !s.rangeCount) return false;
  let node: Node | null = s.getRangeAt(0).startContainer;
  if (!ed.contains(node)) return false;
  const brk = document.createElement('div');
  brk.className = 'brk';
  brk.dataset.brk = kind;
  brk.contentEditable = 'false';
  brk.innerHTML = `<span>${brkLabel(kind)}</span>`;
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
  if (block.nodeType === 1 && /^(OL|UL)$/.test((block as HTMLElement).tagName) && rest.firstElementChild) block = splitList(block as HTMLElement, rest.firstElementChild as HTMLElement);
  container.insertBefore(brk, block.nextSibling);
  let after = rest.firstChild as HTMLElement | null;
  if (!after || !(after.textContent ?? '').trim()) {
    after = document.createElement('p');
    after.innerHTML = '<br>';
    // ngắt trang ở cuối vùng nhiều cột: đoạn mới vẫn thuộc vùng cột
    const box = kind === 'page' && (block as HTMLElement).classList?.contains('cols') ? (block.cloneNode(false) as HTMLElement) : null;
    if (box) box.appendChild(after);
    container.insertBefore(box ?? after, brk.nextSibling);
  } else {
    container.insertBefore(rest, brk.nextSibling);
    after = brk.nextSibling as HTMLElement;
  }
  if (block.nodeType === 1 && !(block.textContent ?? '').trim() && !(block as HTMLElement).querySelector('img,table')) (block as HTMLElement).innerHTML = (block as HTMLElement).classList.contains('cols') ? '<p><br></p>' : '<br>';
  placeCaret(after);
  return brk;
}
/** khối cuối còn chiếm chỗ trên trang (bỏ qua đoạn chữ ẩn ở cuối tệp) */
export function lastShownChild(ed: Element): Element | null { let e = ed.lastElementChild; while (e?.previousElementSibling && !e.getClientRects().length) e = e.previousElementSibling; return e; }
/** Tệp kết thúc bằng đoạn trống để ẩn sau bảng: con trỏ ở cuối tệp nằm ngoài mọi đoạn, gõ vào thì chữ rơi trần ra vùng soạn. Sắp gõ thì cho đoạn
 *  đó hiện lại và đặt con trỏ vào trong, như đoạn cuối bình thường */
export function showTailPara(ed: HTMLElement) {
  const s = window.getSelection(), p = ed.lastElementChild as HTMLElement | null;
  if (!s?.isCollapsed || !p) return;
  // chữ trong đoạn ẩn cuối tệp (hoặc tệp chỉ có đoạn ẩn): để yên đoạn đó, mở một đoạn mới ngay sau
  const at = s.anchorNode === ed ? s.anchorOffset >= Array.prototype.indexOf.call(ed.childNodes, p) : p.contains(s.anchorNode);
  if (p.matches('p.hid') && p.textContent && at) { const n = document.createElement('p'); n.innerHTML = '<br>'; p.after(n); placeCaret(n); return; }
  // tệp kết thúc bằng bảng, không có đoạn nào sau đó: mở đoạn mới sau bảng để chữ không rơi trần ra vùng soạn
  if (p.tagName === 'TABLE' && s.anchorNode === ed && s.anchorOffset > Array.prototype.indexOf.call(ed.childNodes, p)) { const n = document.createElement('p'); n.innerHTML = '<br>'; p.after(n); placeCaret(n); return; }
  if (s.anchorNode !== ed || !p.matches('p.hid') || p.textContent || !at) return;
  p.classList.remove('hid'); if (!p.className) p.removeAttribute('class');
  const m = p.getAttribute('data-mrpr'); if (m) p.setAttribute('data-mrpr', m.replace(/<w:vanish\b[^>]*\/>/g, ''));
  placeCaret(p);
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

/** Độ dời ngang (lề đối xứng, mirrorBlocks) còn lại từ lần chia trang TRƯỚC: bảng lúc đó nằm ở trang khác lề. Sau khi chia trang mirrorBlocks
    đặt lại độ dời của bảng, còn lớp phủ thì không, nên vị trí lớp phủ phải tính theo chỗ chưa dời (Tập 8 bảng 12.5.1: hàng tiêu đề lặp
    lại lệch trái 19 px so với thân bảng, đường kẻ thừa ở lề dưới) */
const transX = (t: HTMLElement) => parseFloat(t.style.translate) || 0;
/* Lớp phủ khi bảng chạy qua trang (pha 4, sau khi đã đo lại): hàng tiêu đề lặp lại ở đầu trang và "mặt nạ" che đường viền
   dọc của hàng bị ngắt chỗ lề dưới – khe giữa hai trang – lề trên, vẽ viền dưới phần hàng ở trang trước và viền trên phần hàng
   ở trang sau như Word. Nằm trong .body-flow ngoài .ed (không sửa, không lưu, không lẫn vào chữ/tìm kiếm/hoàn tác của tài liệu). */
function tableOverlay(flow: HTMLElement, ed: HTMLElement, fr: DOMRect, z: number, G: PageGeo, B: (pg: number) => number, T: (pg: number) => number,
  ops: PlanOp[], bands: { grp: number; table: HTMLTableElement; row: HTMLTableRowElement; pg: number; hdr: boolean; whole?: boolean }[], reps: { table: HTMLTableElement; hdr: HTMLTableRowElement[]; pg: number }[], keep?: HTMLElement | null) {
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
  // việc đã làm theo từng hàng bị ngắt (bảng nghìn trang: nghìn mặt nạ, nghìn việc – dò hết cho mỗi mặt nạ thì mất hàng giây)
  type Cut = Extract<PlanOp, { kind: 'gap' | 'push' | 'trgap' }>;
  const byGrp = new Map<number, Cut[]>();
  for (const op of ops) if ((op.kind === 'gap' || op.kind === 'push' || op.kind === 'trgap') && op.grp !== undefined) { const l = byGrp.get(op.grp); if (l) l.push(op); else byGrp.set(op.grp, [op]); }
  const boxes = new Map<HTMLTableElement, DOMRect>(), boxOf = (t: HTMLTableElement) => { let q = boxes.get(t); if (!q) boxes.set(t, (q = t.getBoundingClientRect())); return q; };
  for (const b of bands) {
    let y1 = -Infinity;
    for (const op of byGrp.get(b.grp) ?? []) {
      if (op.pg !== b.pg) continue;
      const y = op.kind !== 'push' ? (op.gap ? (natRect(op.gap, z).top - fr.top) / z : -Infinity)
        : (natRect(op.el, z).top - fr.top) / z - (parseFloat(op.el.style.marginTop) || 0) + (op.m0 ?? 0);
      y1 = Math.max(y1, y);
    }
    const limit = G.top(b.pg) + G.h(b.pg) - B(b.pg);
    if (b.row.dataset.mb !== undefined) delete b.row.dataset.mb; // viền đang trong suốt (mirrorBorders): đọc màu thật, dấu đặt lại ngay sau đó
    const c0 = b.row.cells[0]; const cs = c0 ? getComputedStyle(c0) : null;
    // cả hàng sang trang (hàng dưới ô gộp dọc): che từ đúng đường viền trên của hàng – viền đó thành viền dưới của bảng ở trang trước,
    // kẻ hết bề rộng bảng (dưới cả ô gộp) như Word
    if (b.whole) y1 = (natRect(b.row, z).top - fr.top) / z - (cs ? parseFloat(cs.borderTopWidth) || 0 : 0) / 2;
    if (!isFinite(y1)) y1 = limit;
    y1 = Math.min(y1, limit);
    const y2 = G.top(b.pg + 1) + T(b.pg + 1);
    if (y2 - y1 < 1) continue;
    const tr = boxOf(b.table);
    const m = document.createElement('div');
    const a1 = G.top(b.pg) + G.h(b.pg) - y1, a2 = G.top(b.pg + 1) - y1;
    m.className = 'pg-mask';
    (m as OvlEl).__t = b.table;
    m.style.cssText = `position:absolute;box-sizing:border-box;left:${(tr.left - edR.left) / z - transX(b.table) - 1}px;width:${tr.width / z + 2}px;top:${y1 - eTop}px;height:${y2 - y1}px;`
      + `background:linear-gradient(to bottom, ${pageBg} 0px, ${pageBg} ${a1}px, ${gapBg} ${a1}px, ${gapBg} ${a2}px, ${pageBg} ${a2}px);`
      + (cs ? `border-top:${b.whole ? line(cs.borderTopWidth, cs.borderTopStyle, cs.borderTopColor) : line(cs.borderBottomWidth, cs.borderBottomStyle, cs.borderBottomColor)};${b.hdr ? '' : `border-bottom:${line(cs.borderTopWidth, cs.borderTopStyle, cs.borderTopColor)};`}` : '');
    add.push(m);
  }
  const done = new Set<string>();
  const parW = new Map<HTMLElement, number[]>(); // bề rộng thật các đoạn của hàng tiêu đề gốc
  const nth = new Map<Element, number>(); ed.querySelectorAll('table').forEach((t, i) => nth.set(t, i));
  const heads = new Map<HTMLTableElement, { hdr: HTMLTableRowElement[]; tb: HTMLTableElement }>(); // hàng tiêu đề đã dựng của từng bảng: các trang sau chép lại, chỉ khác độ cao
  for (const r of reps) {
    const key = r.pg + '|' + (nth.get(r.table) ?? -1);
    if (done.has(key) || !r.hdr.length) continue;
    done.add(key);
    const y = G.top(r.pg) + T(r.pg), had = heads.get(r.table);
    if (had && had.hdr === r.hdr) { const c = had.tb.cloneNode(true) as HTMLTableElement; c.style.top = y - eTop + 'px'; (c as unknown as OvlEl).__t = r.table; add.push(c); continue; }
    const tb = r.table.cloneNode(false) as HTMLTableElement;
    tb.removeAttribute('id');
    if (tb.dataset.sx !== undefined) unSx(tb); // dời theo trang ngang (lề !important) không áp cho bản sao đặt tuyệt đối
    const body = document.createElement('tbody');
    for (const row of r.hdr) {
      const c = row.cloneNode(true) as HTMLTableRowElement;
      delete c.dataset.mb; delete c.dataset.mirk; c.style.translate = ''; clearMirror(c); // lề đối xứng: cả bản sao dời theo trang của nó (mirrorBorders)
      c.querySelectorAll<HTMLElement>('[style*="translate"]').forEach((x) => { x.style.translate = ''; });
      c.querySelectorAll('.pg-gap').forEach((x) => x.remove());
      c.querySelectorAll('[id]').forEach((x) => x.removeAttribute('id'));
      c.querySelectorAll('.tsel').forEach((x) => x.classList.remove('tsel')); // dấu chọn ô chỉ ở ô thật: bản sao mang theo thì lệnh tưởng chọn thừa ô, chọn cả bảng thành chọn lẻ (L40-01)
      // chữ trong bản sao xuống dòng đúng như hàng gốc: viền gộp ở bản sao làm ô rộng hơn 0,3 px, đủ giữ thêm một chữ (Tập 2 trang 59)
      let pw = parW.get(row); if (!pw) parW.set(row, pw = Array.from(row.querySelectorAll('p'), (p) => p.getBoundingClientRect().width / z));
      c.querySelectorAll('p').forEach((p, i) => { if (pw![i] > 0 && !p.style.width) { p.style.boxSizing = 'border-box'; p.style.width = pw![i].toFixed(3) + 'px'; } });
      Array.from(c.cells).forEach((cell, i) => {
        const rc = row.cells[i]?.getBoundingClientRect();
        if (rc) { cell.style.width = rc.width / z + 'px'; cell.style.height = rc.height / z + 'px'; cell.style.boxSizing = 'border-box'; }
      });
      body.appendChild(c);
    }
    // hàng tiêu đề có ô gộp ngang: bề rộng cột phải theo lưới cột của bảng gốc, không thì bố cục cố định chia đều các cột trong ô gộp
    // (Phụ lục 3 trang 8–14: hàng tiêu đề lặp lại lệch cột so với thân bảng)
    const cg0 = Array.from(r.table.children).find((k) => k.tagName === 'COLGROUP');
    const nc = Math.max(...r.hdr.map((x) => Array.from(x.cells).reduce((a, c) => a + c.colSpan, 0)));
    // bề rộng đo từ một hàng đủ cột của bảng: bảng tự co giãn cột (layout auto) thì cột thật khác bề rộng ghi ở <col> – hàng tiêu đề lặp lại
    // lệch khỏi thân bảng (BC KTKT trang 18)
    const full = Array.from(r.table.rows).find((x) => !x.classList.contains('pg-gap') && x.cells.length === nc && Array.from(x.cells).every((c) => c.colSpan === 1) && x.getClientRects().length > 0);
    if (full) { const g = document.createElement('colgroup'); Array.from(full.cells).forEach((c) => { const col = document.createElement('col'); col.style.width = c.getBoundingClientRect().width / z + 'px'; g.appendChild(col); }); tb.appendChild(g); }
    else if (cg0) tb.appendChild(cg0.cloneNode(true));
    tb.appendChild(body);
    const tr = r.table.getBoundingClientRect();
    tb.style.position = 'absolute'; tb.style.left = (tr.left - edR.left) / z - transX(r.table) + 'px'; tb.style.top = y - eTop + 'px';
    tb.style.width = tr.width / z + 'px'; tb.style.margin = '0'; tb.style.tableLayout = 'fixed'; tb.style.background = pageBg;
    tb.classList.add('pg-hdr');
    (tb as unknown as OvlEl).__t = r.table; heads.set(r.table, { hdr: r.hdr, tb });
    add.push(tb);
  }
  if (add.length) ovl.append(...add);
  if (ovl.childNodes.length && !ovl.parentNode) flow.appendChild(ovl);
  else if (!ovl.childNodes.length) ovl.remove();
}
/** phần tử lớp phủ bảng (mặt nạ chỗ ngắt, hàng tiêu đề lặp) nhớ bảng của nó – chia trang từng phần giữ/dời/dựng lại theo bảng */
type OvlEl = HTMLElement & { __t?: HTMLTableElement };
/** chiều cao tối thiểu đang đặt cho hàng (px, cả đường kẻ dưới); 0: không đặt hoặc đặt chính xác */
const hminOf = (r: HTMLTableRowElement): number => {
  if (r.dataset.hrule === 'exact') return 0;
  const h = r.style.height; if (r.dataset.hmin && h.startsWith('calc(')) return +r.dataset.hmin;
  return Math.max(0, ...[r, ...Array.from(r.cells).filter((c) => c.rowSpan === 1)].map((x) => (rowLenPt(x) * 4) / 3));
};
