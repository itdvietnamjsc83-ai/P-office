/* =====================================================================
   Chia trang in và dựng HTML trang in của P.Office Sheet theo thiết lập
   trang thật: khổ giấy, hướng, lề, độ rộng cột/chiều cao hàng thực tế,
   vùng in, hàng tiêu đề lặp lại, ngắt trang thủ công, co giãn vừa trang,
   đầu/chân trang có mã, đường lưới, tiêu đề hàng/cột, biểu đồ và ảnh.
   Dùng chung cho bản xem trước (Tệp › In) và tài liệu in/PDF.
   ===================================================================== */
import { outerBox } from '../slide/ops';
import { shapeHtml } from './shape-view';
import { addr, colName, display, getValue, parseAddr, XL_COLS, XL_ROWS, type Book } from '../formula';
import { sheetChartSvg } from './pivot-chart';
import { hfPicLayer, type HfField } from './hf-pic';
import { cfAt, cfContext, cfCss, cssText, prepareCf, type CfCtx } from './cf';
import { sheetTableCell, tablesOf, tsCssText } from './table-style';
import { digitEm, fontOfSheet, indentPx, mdwOf, CW, PAPER_MM, RH, cellsExtent, scaleOf, type SheetData, type Style, type Cell, colStyleOf } from './model';
import { fsAdjust } from '../../shell/min-font';
import { autofitLoadedRows, famOf, fitNumber, lineBox, setFitFont, wrapBreaks } from './fit';
import { CELL_IN, canSpill, spillOf } from './spill';
import { liveChartSpec } from './drawing';
import { borderCss, cellBgImage, innerTextCss, textDeco, cssText as objCss } from './style-css';
import { PX_PER_MM, hfHtml, splitHf } from '../../shell/print';

export const HEAD_W = 40, HEAD_H = 24; // tiêu đề hàng/cột (px) như trên lưới
export interface SheetPage { /** vùng in thứ mấy */ ai?: number;
  /** các hàng/cột (chỉ số) in trên trang, theo thứ tự; titleRows: hàng tiêu đề lặp lại ở đầu */
  rowList: number[]; colList: number[]; titleRows: number[]; titleCols: number[];
  /** tương thích với các khung nhìn cũ: ô đầu và số hàng/cột */
  r: number; c: number; rows: number; cols: number;
}
/** dims: khổ in dùng được (px ở 100%) và phần tiêu đề hàng/cột, tiêu đề in – để tính tỉ lệ khi kéo ngắt trang (Xem ngắt trang) */
export type PrintArea = { r0: number; c0: number; r1: number; c1: number };
export interface SheetLayout { pages: SheetPage[]; pw: number; ph: number; scale: number; colChunks: number[][]; rowChunks: number[][]; /** từng vùng in (nhiều vùng rời nhau thì mỗi vùng bắt đầu trang mới) */ areas: { rect: PrintArea; colChunks: number[][]; rowChunks: number[][] }[]; cpp: number; rpp: number; dims: { usableW: number; usableH: number; headW: number; headH: number; titleW: number; titleH: number } }

const parseRef = (s: string) => parseAddr(s.replace(/\$/g, '').trim().toUpperCase());
/** Vùng in "A1:D8", "B2", "A:C", "1:20" → rect; sai cú pháp → null */
export function parseArea(s: string): PrintArea | null {
  const m = /^\s*(?:'(?:[^']|'')*'!|[^'!]*!)?\$?([A-Za-z]{1,3})?\$?(\d+)?(?:\s*:\s*\$?([A-Za-z]{1,3})?\$?(\d+)?)?\s*$/.exec(s ?? '');
  if (!m || (!m[1] && !m[2]) || (!!m[1] !== !!(m[3] ?? m[1])) || (!m[3] && !m[4] && !(m[1] && m[2]))) return null;
  const [c1, r1, c2, r2] = [m[1], m[2], m[3] || (m[4] ? undefined : m[1]), m[4] || (m[3] ? undefined : m[2])];
  if (!!c1 !== !!c2 || !!r1 !== !!r2) return null;
  const a = parseRef((c1 ?? 'A') + (r1 ?? 1)), b = parseRef((c2 ?? 'XFD') + (r2 ?? XL_ROWS)); if (!a || !b) return null;
  return { r0: Math.min(a[0], b[0]), r1: Math.max(a[0], b[0]), c0: Math.min(a[1], b[1]), c1: Math.max(a[1], b[1]) };
}
/** Vùng in gồm nhiều vùng rời nhau: "A1:Y200,A250:Y400" (ngăn bằng dấu phẩy hoặc chấm phẩy) */
export const parseAreas = (s: string): PrintArea[] => ((s ?? '').match(/(?:'(?:[^']|'')*'|[^,;'])+/g) ?? []).map(parseArea).filter((x): x is PrintArea => !!x);
/** "$1:$2" → [0, 1] */
/** "$A:$B" → [0, 1] (tối đa 20 cột) */
export function parseTitleCols(s: string | undefined): number[] {
  const m = /\$?([A-Z]{1,3})\s*:\s*\$?([A-Z]{1,3})/i.exec(s ?? ''); if (!m) return [];
  const idx = (t: string) => t.toUpperCase().split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const a = idx(m[1]), b = idx(m[2]); const out: number[] = [];
  for (let c = Math.min(a, b); c <= Math.max(a, b) && out.length < 20; c++) out.push(c);
  return out;
}
export function parseTitleRows(s: string): number[] {
  const m = /\$?(\d+)\s*:\s*\$?(\d+)/.exec(s ?? ''); if (!m) return [];
  const a = +m[1] - 1, b = +m[2] - 1; const out: number[] = [];
  for (let r = Math.min(a, b); r <= Math.max(a, b) && out.length < 20; r++) out.push(r);
  return out;
}

/** độ rộng cột trên lưới (px) */
const gw = (sd: SheetData, c: number) => sd.colW?.[c] ?? sd.defColW ?? CW;
/** Khi in, Excel tính độ rộng cột theo bề rộng chữ số thật của phông chuẩn trên giấy, không theo số đã làm tròn về điểm ảnh của màn hình
    (Calibri 11: 7,43 so với 7 px → cột in rộng hơn 6 %; Arial 11: 8,16 so với 8). Đã đối chiếu tỉ lệ in Excel ghi sẵn trong tệp thật.
    Số cột mỗi trang và tỉ lệ Vừa n trang nhờ vậy giống Excel; chỗ xuống dòng, #### vẫn lấy theo lưới. */
export const printK = (sd: SheetData) => { const f = fontOfSheet(sd); return Math.min(1.15, Math.max(0.9, (digitEm(f.name) * f.size * 96) / 72 / mdwOf(sd))); };
const cw = (sd: SheetData, c: number) => gw(sd, c) * printK(sd);
/* Hàng chưa đặt chiều cao tự cao theo chữ trên lưới → bản in tính đúng như vậy (không thì chữ bị cắt, chia trang thiếu chỗ) */
const AUTO_H = new WeakMap<SheetData, Record<number, number>>();
const autoH = (sd: SheetData): Record<number, number> => {
  let m = AUTO_H.get(sd);
  if (!m) { const def = sd.defRowH ?? RH, t: SheetData = { ...sd, defFont: fontOfSheet(sd) }; autofitLoadedRows(t, def, (c) => gw(sd, c), true); m = t.rowH ?? {}; AUTO_H.set(sd, m); }
  return m;
};
const rh = (sd: SheetData, r: number) => sd.rowH?.[r] ?? autoH(sd)[r] ?? sd.defRowH ?? RH;

/** Vùng dữ liệu cần in: vùng in đã đặt hoặc vùng dùng (ô có nội dung, vùng trộn, biểu đồ, ảnh) */
export function printRanges(sd: SheetData): PrintArea[] {
  const list = parseAreas(sd.setup.printArea); if (!list.length) return [usedRange(sd)];
  // cả cột, cả hàng: chỉ in tới ô cuối có nội dung
  if (!list.some((a) => a.r1 >= XL_ROWS - 1 || a.c1 >= XL_COLS - 1)) return list;
  const u = usedRange(sd);
  return list.map((a) => ({ ...a, r1: a.r1 >= XL_ROWS - 1 ? Math.max(a.r0, u.r1) : a.r1, c1: a.c1 >= XL_COLS - 1 ? Math.max(a.c0, u.c1) : a.c1 }));
}
function usedRange(sd: SheetData): PrintArea {
  let [mr, mc] = cellsExtent(sd.cells).ink;
  sd.merges?.forEach((m) => { mr = Math.max(mr, m.r1); mc = Math.max(mc, m.c1); });
  const extend = (x: number, y: number) => { // px lưới (không kể tiêu đề) → hàng/cột chứa điểm
    let c = 0, acc = 0; while (c < 500 && acc + gw(sd, c) < x) { acc += gw(sd, c); c++; }
    let r = 0, accY = 0; while (r < 5000 && accY + rh(sd, r) < y) { accY += rh(sd, r); r++; }
    mr = Math.max(mr, r); mc = Math.max(mc, c);
  };
  sd.charts?.forEach((ch) => { if (!ch.hidden) extend(ch.x - HEAD_W + ch.spec.w, ch.y - HEAD_H + ch.spec.h); });
  sd.pics?.forEach((p) => { if ((p.src || p.shape) && !p.hidden) { const b = outerBox({ x: p.x, y: p.y, w: p.w, h: p.h, rot: p.shape?.rot }); extend(b.x + b.w, b.y + b.h); } });
  if (mr < 0) { mr = 0; mc = 0; }
  return { r0: 0, c0: 0, r1: mr, c1: mc };
}

/** Ngắt trang thủ công còn hiệu lực theo chiều nào: chiều đặt số trang cụ thể thì bỏ qua, chiều Tự động (hoặc theo tỉ lệ %) thì giữ (như Excel) */
export function breaksOn(st: SheetData['setup']): { rows: boolean; cols: boolean } { const sc = scaleOf(st); return sc.kind === 'pct' ? { rows: true, cols: true } : { rows: !sc.h, cols: !sc.w }; }
/** có ngắt trang thủ công trước hàng/cột i không, kể cả ngắt nằm ở các hàng/cột đang ẩn ngay trước nó (prev = hàng/cột hiện liền trước) */
export const breakIn = (breaks: number[] | undefined, prev: number, i: number): boolean => !!breaks?.some((b) => b > prev && b <= i);

/** Chia trang: xuống dưới rồi sang phải (như Excel). hidden: hàng đang ẩn do lọc/nhóm. */
export function layoutPages(sd: SheetData, hidden: Set<number> = new Set()): SheetLayout {
  const st = sd.setup;
  const [w, h] = PAPER_MM[st.paper] ?? PAPER_MM.A4;
  const [pw, ph] = st.orient === 'landscape' ? [h, w] : [w, h];
  const usableW = Math.max(60, (pw - (st.margins[1] + st.margins[3]) * 10) * PX_PER_MM);
  const usableH = Math.max(60, (ph - (st.margins[0] + st.margins[2]) * 10) * PX_PER_MM);
  const headW = st.headings ? HEAD_W : 0, headH = st.headings ? HEAD_H : 0;
  const parts = printRanges(sd).map((rg) => {
    const titleRows = parseTitleRows(st.titleRows).filter((r) => r <= rg.r1);
    const titleCols = parseTitleCols(st.titleCols).filter((c) => c <= rg.c1 && cw(sd, c) > 0);
    const cols: number[] = []; for (let c = rg.c0; c <= rg.c1; c++) if (cw(sd, c) > 0) cols.push(c);
    const rows: number[] = []; for (let r = rg.r0; r <= rg.r1; r++) if (rh(sd, r) > 0 && !hidden.has(r)) rows.push(r); // hàng tiêu đề lặp trong vùng in vẫn in ở chỗ của nó (trang đầu), các trang sau lặp lại
    const titleH = titleRows.reduce((a, r) => a + rh(sd, r), 0), titleW = titleCols.reduce((a, c) => a + cw(sd, c), 0);
    return { rect: rg, titleRows, titleCols, cols, rows, titleH, titleW, totalW: cols.reduce((a, c) => a + cw(sd, c), 0) + headW + titleW, totalH: rows.reduce((a, r) => a + rh(sd, r), 0) + headH + titleH, colChunks: [] as number[][], rowChunks: [] as number[][] };
  });
  const totalW = Math.max(...parts.map((p) => p.totalW)), totalH = parts.reduce((a, p) => a + p.totalH, 0);
  // Co giãn như Excel: tỉ lệ % cố định, hoặc vừa w trang rộng × h trang cao (không phóng to quá 100%); mọi vùng in cùng một tỉ lệ
  const sc = scaleOf(st);
  let scale = sc.kind === 'pct' ? sc.pct / 100 : Math.min(1, sc.w ? (usableW * sc.w) / totalW : 1, sc.h ? (usableH * sc.h) / totalH : 1);
  // vừa n trang: tỉ lệ là số nguyên phần trăm, làm tròn xuống (như Excel)
  scale = Math.max(0.1, sc.kind === 'pct' ? Math.round(scale * 1000) / 1000 : Math.floor(scale * 100 + 1e-6) / 100);
  const chunk = (list: number[], size: (i: number) => number, lim: number, breaks: number[] | undefined, limFirst = lim): number[][] => {
    const out: number[][] = []; let cur: number[] = []; let acc = 0, prev = -1;
    for (const i of list) {
      const s = size(i), brk = !!breaks && breakIn(breaks, prev, i); prev = i;
      if (cur.length && (acc + s > (out.length ? lim : limFirst) + 0.5 || brk)) { out.push(cur); cur = []; acc = 0; }
      cur.push(i); acc += s;
    }
    if (cur.length) out.push(cur);
    return out.length ? out : [[]];
  };
  for (let it = 0; it < 95; it++) {
    for (const p of parts) {
      const { cols, rows, titleRows, titleCols, titleW, titleH } = p;
      const limW = usableW / scale - headW - titleW, limH = usableH / scale - headH - titleH;
      // trang/cột đầu đã chứa sẵn hàng/cột tiêu đề thì không phải chừa chỗ lặp
      const firstHasT = rows.length > 0 && titleRows.length > 0 && rows[0] <= titleRows[titleRows.length - 1];
      const firstHasTc = cols.length > 0 && titleCols.length > 0 && cols[0] <= titleCols[titleCols.length - 1];
      p.colChunks = chunk(cols, (c) => cw(sd, c), limW, breaksOn(st).cols ? sd.breaks?.cols : undefined, firstHasTc ? limW + titleW : limW);
      p.rowChunks = chunk(rows, (r) => rh(sd, r), limH, breaksOn(st).rows ? sd.breaks?.rows : undefined, firstHasT ? limH + titleH : limH);
    }
    // vừa n trang: chỗ cắt theo ranh giới cột/hàng có thể sinh thêm trang → thu nhỏ dần tới khi vừa (như Excel)
    if (sc.kind !== 'fit' || ((!sc.w || parts.every((p) => p.colChunks.length <= sc.w)) && (!sc.h || parts.reduce((a, p) => a + p.rowChunks.length, 0) <= Math.max(sc.h, parts.length))) || scale <= 0.1) break;
    scale = Math.max(0.1, Math.round(scale * 100 - 1) / 100);
  }
  const pages: SheetPage[] = [];
  parts.forEach(({ titleRows, titleCols, colChunks, rowChunks }, ai) => {
    const add = (cc: number[], rr: number[]) => {
      const tr = rr.length && rr[0] > (titleRows[titleRows.length - 1] ?? -1) ? titleRows : [];
      const tc = cc.length && cc[0] > (titleCols[titleCols.length - 1] ?? -1) ? titleCols : [];
      pages.push({ ai, rowList: rr, colList: cc, titleRows: tr, titleCols: tc, r: rr[0] ?? 0, c: cc[0] ?? 0, rows: rr.length ? rr[rr.length - 1] - rr[0] + 1 : 0, cols: cc.length ? cc[cc.length - 1] - cc[0] + 1 : 0 });
    };
    // Thứ tự trang như Excel: mặc định xuống hết các hàng rồi mới sang cột kế; "overThenDown" = sang hết các cột rồi mới xuống
    if (st.pageOrder === 'overThenDown') { for (const rr of rowChunks) for (const cc of colChunks) add(cc, rr); }
    else for (const cc of colChunks) for (const rr of rowChunks) add(cc, rr);
  });
  const { colChunks, rowChunks, titleW, titleH } = parts[0];
  return { pages, pw, ph, scale, colChunks, rowChunks, areas: parts.map((p) => ({ rect: p.rect, colChunks: p.colChunks, rowChunks: p.rowChunks })), cpp: colChunks[0]?.length || 1, rpp: rowChunks[0]?.length || 1, dims: { usableW, usableH, headW, headH, titleW, titleH } };
}

const bw = (k?: Style['bt'], col?: string) => borderCss(k, col) ?? '';
const escH = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const wrapLike = (s: Style | undefined) => !!s?.wrap || s?.align === 'justify' || s?.align === 'dist' || s?.valign === 'justify' || s?.valign === 'dist';
/** Kiểu ô → CSS nội tuyến (giống lưới trên màn hình) */
export function styleCss(s: Style | undefined, numeric: boolean, err = false, fsize?: number, w = Infinity): string {
  const out: string[] = [];
  if (s?.b) out.push('font-weight:700'); if (s?.i) out.push('font-style:italic');
  const deco = objCss(textDeco(s)); if (deco) out.push(deco);
  if (s?.fill) out.push(`background:${s.fill}`); const img = cellBgImage(s); if (img) out.push(`background-image:${img.replace(/"/g, '&quot;')}`);
  if (s?.color) out.push(`color:${s.color}`);
  if (s?.font) out.push(`font-family:'${s.font}','PO Symbols'`); if (s?.size) out.push(`font-size:${s.size}pt`);
  if (s?.valign) out.push(`vertical-align:${s.valign === 'justify' ? 'top' : s.valign === 'dist' ? 'middle' : s.valign}`);
  const a = s?.align;
  out.push(`text-align:${a === 'ca' ? 'center' : a === 'fill' ? 'left' : a === 'dist' ? 'justify;text-align-last:justify' : a ?? (numeric ? 'right' : err ? 'center' : 'left')}`);
  // giữ dấu xuống dòng (Alt+Enter) và ngắt từ dài đúng như lưới; số không bao giờ xuống dòng
  if (!numeric && wrapLike(s)) out.push('white-space:pre-wrap;overflow-wrap:anywhere');
  const ind = indentPx(s, numeric ? Infinity : w); if (ind) { const v = 4 + ind; if (a === 'right' || a === 'dist') out.push(`padding-right:${v}px`); if (a !== 'right') out.push(`padding-left:${v}px`); }
  if (s?.dir) out.push(`direction:${s.dir}`);
  if (fsize) out.push(`font-size:${fsize}pt`);
  if (s?.bt) out.push(`border-top:${bw(s.bt, s.btC)}`); if (s?.bb) out.push(`border-bottom:${bw(s.bb, s.bbC)}`); if (s?.bl) out.push(`border-left:${bw(s.bl, s.blC)}`); if (s?.br) out.push(`border-right:${bw(s.br, s.brC)}`);
  return out.join(';');
}

/** định dạng có điều kiện khi in: tính sẵn một lần cho mỗi phiên bản trang tính (dùng lại cho mọi trang in) */
const CF_CACHE = new WeakMap<SheetData, { book: Book; si: number; ctx: CfCtx; prep: ReturnType<typeof prepareCf> }>();
function cfOf(book: Book, si: number, sd: SheetData) {
  if (!sd.cf?.length) return null;
  const hit = CF_CACHE.get(sd);
  if (hit && hit.book === book && hit.si === si) return hit;
  const ctx = cfContext(book, si, sd.cells);
  const v = { book, si, ctx, prep: prepareCf(sd.cf, ctx) };
  CF_CACHE.set(sd, v);
  return v;
}
export interface PageHtmlOpts { book: Book; /** mọi trang tính của sổ (PivotChart lấy số liệu của báo cáo ở trang khác) */ sheets?: SheetData[]; si: number; sd: SheetData; pg: SheetPage; pageNo: number; pages: number; file?: string; hidden?: Set<number>; /** thứ tự trang trong trang tính (1 = trang đầu) */ nth?: number; /** không vẽ đầu/chân trang (dạng xem Bố cục trang tự vẽ phần sửa được) */ noHf?: boolean; /** mức thu nhỏ của màn hình đang xem trang (dạng xem Bố cục trang) */ zx?: number }
/** HTML một trang in (đặt trong .po-page có kích thước pw×ph mm) */
export function pageHtml(o: PageHtmlOpts): string {
  const { book, si, sd, pg } = o;
  const st = sd.setup;
  const lay = layoutPages(sd, o.hidden);
  const dfont = fontOfSheet(sd); setFitFont(dfont);
  const kz = lay.scale * (o.zx ?? 1), thA = kz < 1 ? fsAdjust(famOf(undefined, sd.defFont ? { name: sd.defFont.name ?? 'Arial', size: 9 } : { name: 'Arial', size: 9 }), 9, false, false, kz) : null, th = thA ? `<th style="font-size-adjust:${thA}">` : '<th>';
  const rows = [...pg.titleRows, ...pg.rowList];
  const cols = [...(pg.titleCols ?? []), ...pg.colList];
  const colSet = new Set(cols), rowSet = new Set(rows), kw = printK(sd);
  const covered = new Set<string>();
  sd.merges?.forEach((m) => { for (let r = m.r0; r <= m.r1; r++) for (let c = m.c0; c <= m.c1; c++) if (r !== m.r0 || c !== m.c0) covered.add(addr(r, c)); });
  const mergeAt = (r: number, c: number) => sd.merges?.find((m) => m.r0 === r && m.c0 === c);
  const widthOf = cols.reduce((a, c) => a + cw(sd, c), 0) + (st.headings ? HEAD_W : 0);
  const colgroup = `<colgroup>${st.headings ? `<col style="width:${HEAD_W}px">` : ''}${cols.map((c) => `<col style="width:${cw(sd, c)}px">`).join('')}</colgroup>`;
  const head = st.headings ? `<tr style="height:${HEAD_H}px"><th></th>${cols.map((c) => `${th}${colName(c)}</th>`).join('')}</tr>` : '';
  const cf = cfOf(book, si, sd);
  const hasTables = tablesOf(sd).length > 0;
  const colCell = (c: number): Cell | undefined => { const s = colStyleOf(sd, c); return s ? { v: '', s } : undefined; }; // ô trống: định dạng mặc định của cột
  /* In thu nhỏ: trình duyệt nhân độ dày viền với tỉ lệ rồi cắt phần lẻ (2 px × 0,89 còn 1 px) nên viền đậm in mảnh như viền thường, nét đôi mất một nét.
     Viền in giữ đúng độ dày của kiểu nét, không theo tỉ lệ trang */
  const bz = (css: string) => (lay.scale === 1 ? css : css.replace(/(border-(?:top|bottom|left|right):)(\d+(?:\.\d+)?)px/g, (_, a: string, w: string) => `${a}${((+w + 0.02) / lay.scale).toFixed(3)}px`));
  // viền dùng chung hai ô: nét có thể ghi ở ô bên cạnh (kể cả ô ngoài trang in) hoặc ở ô con của vùng gộp – lấy như lưới
  const side = (r: number, c: number, k: 'bt' | 'bb' | 'bl' | 'br') => { const q = r < 0 || c < 0 ? undefined : sd.cells[addr(r, c)]?.s ?? colStyleOf(sd, c); return borderCss(q?.[k], q?.[(k + 'C') as 'btC']); };
  const edges = (r: number, c: number, mg?: { r1: number; c1: number }): { css: string; segs: string } => {
    const r1 = mg?.r1 ?? r, c1 = mg?.c1 ?? c; let css = '', segs = '';
    const run = (name: string, list: { v?: string; n: number }[]) => {
      if (list.every((x) => x.v === list[0]?.v)) { if (list[0]?.v) css += `border-${name}:${list[0].v};`; return; }
      css += `border-${name}:none;`;
      const hor = name === 'top' || name === 'bottom'; let at = 0;
      for (const x of list) { if (x.v) segs += `<i style="position:absolute;${name}:0;${hor ? 'left' : 'top'}:${at}px;${hor ? 'width' : 'height'}:${x.n}px;${bz(`border-${name}:${x.v}`)}"></i>`; at += x.n; }
    };
    const cl: number[] = [], rl: number[] = [];
    for (let k = c; k <= c1; k++) if (colSet.has(k)) cl.push(k); for (let k = r; k <= r1; k++) if (rowSet.has(k)) rl.push(k);
    run('top', cl.map((k) => ({ v: side(r, k, 'bt') ?? side(r - 1, k, 'bb'), n: cw(sd, k) }))); run('bottom', cl.map((k) => ({ v: side(r1, k, 'bb') ?? side(r1 + 1, k, 'bt'), n: cw(sd, k) })));
    run('left', rl.map((k) => ({ v: side(k, c, 'bl') ?? side(k, c - 1, 'br'), n: rh(sd, k) }))); run('right', rl.map((k) => ({ v: side(k, c1, 'br') ?? side(k, c1 + 1, 'bl'), n: rh(sd, k) })));
    return { css, segs };
  };
  const body = rows.map((R) => {
    const tds = cols.map((c0) => {
      let r = R, c = c0;
      // ô gộp vắt qua hai trang in: mỗi trang vẽ phần ô của mình, chữ đặt theo cả ô gộp (Excel) – ô con không được bỏ trống làm các ô sau bị dồn cột
      if (covered.has(addr(r, c))) {
        const m = sd.merges!.find((x) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1)!;
        if (rows.find((x) => x >= m.r0 && x <= m.r1) !== r || cols.find((x) => x >= m.c0 && x <= m.c1) !== c) return '';
        r = m.r0; c = m.c0;
      }
      const a = addr(r, c);
      const cell = sd.cells[a] ?? colCell(c);
      let d = display(book, si, a, cell?.s?.fmt);
      const mg = mergeAt(r, c);
      // số/ngày có định dạng không vừa cột → #### như trên lưới (và như Excel in ra)
      if (d.num && d.text && !mg && !cell?.s?.shrink) { const t = fitNumber(d.text, gw(sd, c), cell?.s); if (t !== d.text) d = { ...d, text: t }; }
      let span = '';
      if (mg) {
        let rs = 0, cs = 0; for (let rr = mg.r0; rr <= mg.r1; rr++) if (rowSet.has(rr)) rs++; for (let c2 = mg.c0; c2 <= mg.c1; c2++) if (colSet.has(c2)) cs++;
        span = `${rs > 1 ? ` rowspan="${rs}"` : ''}${cs > 1 ? ` colspan="${cs}"` : ''}`;
      }
      const shown = d.err && st.errorsAs && st.errorsAs !== 'displayed' ? { blank: '', dash: '--', NA: '#N/A' }[st.errorsAs] : d.text;
      let txt = cell?.s?.fmt === 'checkbox' ? (d.text === 'TRUE' || d.text === '1' ? '☑' : '☐') : escH(shown);
      // lấp đầy (*x của mã kế toán): phần trước căn trái, phần sau căn phải; Lặp đầy; xoay chữ, chỉ số trên/dưới
      if (shown === d.text && d.star !== undefined) txt = `<span class="nf-star"><span>${escH(d.text.slice(0, d.star))}</span><span>${escH(d.text.slice(d.star))}</span></span>`;
      else if (cell?.s?.align === 'fill' && d.text) txt = escH(d.text.repeat(Math.max(1, Math.floor((gw(sd, c) - 6) / Math.max(4, d.text.length * 7)))));
      if (cell?.link && !cell.s?.color && d.text) txt = `<span style="color:#1d4ed8;text-decoration:underline">${txt}</span>`; // như lưới
      const inner = innerTextCss(cell?.s);
      if (inner && cell?.s?.va && kz < 1) inner.fontSizeAdjust = fsAdjust(famOf(cell.s, dfont), cell.s.size ?? dfont.size, !!cell.s.b, !!cell.s.i, kz, 0.7) ?? 'none';
      if (inner) txt = `<span style="${objCss(inner)}">${txt}</span>`;
      const cx = cf ? cfAt(cf.prep, r, c, cf.ctx) : null;
      // kiểu bảng nằm dưới định dạng trực tiếp của ô (khai báo sau đè khai báo trước), định dạng có điều kiện nằm trên cùng
      const ts = hasTables ? sheetTableCell(sd, r, c) : null;
      const cfS = cx ? ';' + cssText(cfCss(cx, cell?.s?.fill ?? ts?.fill)) : '';
      const ico = cx?.icon ? `<span class="cf-ico">${cx.icon}</span>` : '';
            let W = 0, H = 0, part = false, dx = 0, dy = 0;
      for (let k = c; k <= (mg ? mg.c1 : c); k++) { if (cw(sd, k) > 0 && !colSet.has(k)) { part = true; if (k < c0) dx += cw(sd, k); } W += cw(sd, k); }
      for (let k = r; k <= (mg ? mg.r1 : r); k++) { if (o.hidden?.has(k)) continue; if (rh(sd, k) > 0 && !rowSet.has(k)) { part = true; if (k < R) dy += rh(sd, k); } H += rh(sd, k); }
      const cs = cell?.s, indW = Math.round(W / kw), ip = indentPx(cs, d.num ? Infinity : indW), ind = ip ? ip - 1 : 0;
      // ô xuống dòng: chữ xuống dòng cùng chỗ như lưới (đúng bề rộng chữ của lưới), phần nhiều hơn chiều cao hàng bị cắt như Excel
      const wl = !d.num && wrapLike(cs);
      if (wl && !cs!.rot && d.text) {
        const iw = Math.max(0, Math.round(W / kw) - CELL_IN - ind); // bề rộng ô trên lưới
        // chỗ xuống dòng lấy đúng như lưới, từng dòng không tự ngắt lại; căn đều: mọi dòng trừ dòng cuối đoạn giãn hết bề rộng
        if (shown === d.text && d.star === undefined && cs!.fmt !== 'checkbox' && !cs!.va) {
          const paras = d.text.split('\n').map((x) => wrapBreaks(x, cs, iw, dfont)), just = cs!.align === 'justify' || cs!.align === 'dist';
          const link = cell?.link && !cs!.color ? 'color:#1d4ed8;text-decoration:underline;' : '';
          txt = paras.map((ls) => ls.map((x, i) => `<span class="ln-fix" style="display:block;white-space:${just ? 'nowrap' : 'pre'};${link}${just && (i < ls.length - 1 || cs!.align === 'dist') ? 'text-align-last:justify' : ''}">${escH(x) || '&#8203;'}</span>`).join('')).join('');
        }
        txt = `<span class="wrap-clip" style="display:block;overflow:hidden;width:${Math.max(0, W - CELL_IN - ind)}px;max-height:${Math.max(0, H - 1)}px">${txt}</span>`;
      }
      // Căn giữa qua vùng chọn, chữ tràn sang ô trống: khung nằm trên các ô được tràn, như lưới
      let over = false;
      const layer = (l: number, w: number, m: number, mid: boolean) => { over = true; const v = cs?.valign === 'top' ? 'flex-start' : cs?.valign === 'middle' ? 'center' : 'flex-end', deco = objCss(textDeco(cs));
        txt = `<span class="ov-span" style="position:absolute;left:${-l}px;top:0;bottom:0;width:${w}px;display:flex;align-items:${v};justify-content:${mid ? 'center' : 'flex-start'};padding:0 5px;box-sizing:border-box;white-space:nowrap;overflow:hidden;text-align:left"><span style="flex:none;margin-left:${m}px;${cs?.indent && (!cs.align || cs.align === 'left') ? `padding-left:${cs.indent * 10}px;` : ''}${deco}">${txt}</span></span>`; };
      const empty = (k: number) => !sd.cells[addr(r, k)]?.v && !sd.merges?.some((m) => r >= m.r0 && r <= m.r1 && k >= m.c0 && k <= m.c1);
      if (shown && cs?.align === 'ca') { let w = cw(sd, c); for (let k = c + 1; k < XL_COLS && sd.cells[addr(r, k)]?.s?.align === 'ca' && !sd.cells[addr(r, k)]?.v; k++) w += cw(sd, k); layer(0, w, 0, true); }
      else if (shown && !d.num && !d.err && !mg && !cx?.icon && d.star === undefined && canSpill(cs)) { const q = spillOf(shown, cs, c, (k) => cw(sd, k), empty); if (q) layer(q.l, q.w, q.m, false); }
      if (part && txt) { over = true; const v = cs?.valign === 'top' || cs?.valign === 'justify' ? 'flex-start' : cs?.valign === 'middle' || cs?.valign === 'dist' ? 'center' : 'flex-end';
        txt = `<span class="mg-part" style="position:absolute;left:${-dx}px;top:${-dy}px;width:${W}px;height:${H}px;box-sizing:border-box;padding:inherit;display:flex;flex-direction:column;justify-content:${v}"><span style="display:block">${txt}</span></span>`; }
      const fsize = cs?.shrink && d.text ? Math.max(6, Math.min(cs.size ?? 11, ((cs.size ?? 11) * (W - 8)) / Math.max(1, d.text.length * 7.2))) : undefined;
      const lh = d.text && !cs?.rot ? lineBox(fsize ? { ...cs, size: fsize } : cs, dfont) : 0;
      const f1 = fsize ? { ...cs, size: fsize } : cs, adj = d.text && kz < 1 ? fsAdjust(famOf(f1, dfont), f1?.size ?? dfont.size, !!f1?.b, !!f1?.i, kz) ?? 'none' : '';
      const mid = !cs?.align && !d.num && (d.text === 'TRUE' || d.text === 'FALSE') ? 'text-align:center;' : '';
      const e = edges(r, c, mg);
      return `<td${span} style="${bz(`${ts ? tsCssText(ts) + ';' : ''}${styleCss(cs, d.num, d.err, fsize, indW)};${mid}${e.css}${d.color ? `color:${d.color};` : ''}${lh ? `line-height:${lh}px;` : ''}${adj ? `font-size-adjust:${adj};` : ''}${part ? 'overflow:hidden;position:relative' : over ? 'overflow:visible;position:relative;z-index:1' : e.segs ? 'overflow:hidden;position:relative' : 'overflow:hidden'}${cfS}`)}">${ico}${cx?.hideValue ? '' : txt}${e.segs}</td>`;
    }).join('');
    return `<tr style="height:${rh(sd, R)}px">${st.headings ? `${th}${R + 1}</th>` : ''}${tds}</tr>`;
  }).join('');
  // đối tượng nổi: biểu đồ, ảnh – theo px lưới, cắt theo vùng trang
  let X0 = 0; for (let c = 0; c < (pg.colList[0] ?? 0); c++) X0 += cw(sd, c);
  const titleW = (pg.titleCols ?? []).reduce((a, c) => a + cw(sd, c), 0);
  let Y0 = 0; for (let r = 0; r < (pg.rowList[0] ?? 0); r++) if (!o.hidden?.has(r)) Y0 += rh(sd, r);
  const pageW = widthOf - (st.headings ? HEAD_W : 0) - titleW, pageH = rows.reduce((a, r) => a + rh(sd, r), 0);
  const offX = (st.headings ? HEAD_W : 0) + titleW, offY = (st.headings ? HEAD_H : 0) + pg.titleRows.reduce((a, r) => a + rh(sd, r), 0);
  const objs: string[] = [];
  const place = (x: number, y: number, w: number, h: number, inner: string, rot?: number) => {
    const lx = x - X0, ly = y - Y0;
    if (rot !== undefined) {
      // hình vẽ: xoay, bóng và nét viền vượt ra ngoài khung vẫn in đủ, chỉ cắt ở mép vùng ô của trang
      const b = outerBox({ x: lx, y: ly, w, h, rot }), m = 24;
      if (b.x + b.w + m <= 0 || b.y + b.h + m <= 0 || b.x - m >= pageW || b.y - m >= pageH) return;
      objs.push(`<div class="po-obj" style="position:absolute;left:${offX}px;top:${offY}px;width:${pageW}px;height:${pageH}px;overflow:hidden;pointer-events:none"><div style="position:absolute;left:${lx}px;top:${ly}px;width:${w}px;height:${h}px${rot ? `;transform:rotate(${rot}deg)` : ''}">${inner}</div></div>`);
      return;
    }
    if (lx + w <= 0 || ly + h <= 0 || lx >= pageW || ly >= pageH) return;
    objs.push(`<div class="po-obj" style="position:absolute;left:${lx + offX}px;top:${ly + offY}px;width:${w}px;height:${h}px;overflow:hidden">${inner}</div>`);
  };
  // Chất lượng nháp: không in đối tượng đồ họa (như Excel)
  if (!st.draft) {
    // biểu đồ nối ô nguồn: vẽ theo giá trị hiện hành (ô công thức chưa có giá trị lưu sẵn – như trên lưới)
    const live = (ch: NonNullable<SheetData['charts']>[number]) => (ch.refs ? liveChartSpec(ch.spec, ch.refs, (sh, r, c, text) => {
      const i = sh ? book.names.indexOf(sh) : si; if (i < 0) return '';
      const a = addr(r, c);
      try { if (text) return display(book, i, a, undefined).text; const v = getValue(book, i, a); return typeof v === 'number' ? String(v) : ''; } catch { return ''; }
    }) : ch.spec);
    sd.charts?.forEach((ch) => !ch.hidden && place((ch.x - HEAD_W) * kw, ch.y - HEAD_H, ch.spec.w * kw, ch.spec.h, sheetChartSvg(o.sheets ?? [sd], ch, { ...live(ch), w: ch.spec.w * kw })));
    sd.pics?.forEach((p) => { if (p.shape && !p.hidden) { place(p.x * kw, p.y, p.w * kw, p.h, shapeHtml({ ...p, w: p.w * kw }), p.shape.rot ?? 0); return; } if (p.src && !p.hidden) place(p.x * kw, p.y, p.w, p.h, `<img src="${p.src}" alt="${escH(p.name ?? '')}" style="width:100%;height:100%;object-fit:fill">`); });
  }
  const hfV = { page: o.pageNo, pages: o.pages, tab: sd.name, file: o.file, scale: st.hfScale !== false ? lay.scale : 1 };
  const hf = (s: string, cls: string) => { const [l, c, r] = splitHf(s).map((x) => hfHtml(x, hfV)); return `<div class="po-hf ${cls}" style="${hfPos(cls)}"><span>${l}</span><span>${c}</span><span>${r}</span></div>`; };
  // đầu/chân trang theo trang đầu khác / chẵn lẻ khác; vị trí theo Lề › Đầu trang, Chân trang; căn theo lề; co giãn theo tài liệu
  const [hdrTxt, ftrTxt] = pickHf(st, o.nth ?? 1, o.pageNo);
  const hm = st.hfMargins ?? [0.76, 0.76];
  const wh = st.hfFirst && (o.nth ?? 1) === 1 ? 'first' : st.hfOddEven && o.pageNo % 2 === 0 ? 'even' : '', hk = wh ? wh + 'H' : 'h', fk = wh ? wh + 'F' : 'f';
  const hfPos = (cls: string) => [cls === 'hdr' ? `top:${hm[0]}cm` : `bottom:${hm[1]}cm`, st.hfAlign === false ? 'left:1.8cm;right:1.8cm' : '', `font-size:${Math.max(5, 11 * (st.hfScale !== false ? lay.scale : 1)).toFixed(1)}pt`, `font-family:'${(sd.defFont?.name ?? 'Arial').replace(/'/g, '')}', Arial, 'PO Symbols', sans-serif`].filter(Boolean).join(';');
  const pad = `${st.margins[0]}cm ${st.margins[1]}cm ${st.margins[2]}cm ${st.margins[3]}cm`;
  const cls = ['po-sheet', st.blackWhite ? 'bw' : '', st.draft ? 'draft' : ''].filter(Boolean).join(' ');
  return `<div class="${cls}" style="padding:${pad};--ml:${st.margins[3]}cm;--mr:${st.margins[1]}cm">${st.draft ? '' : hfPicLayer(st, hk + 'eader' as HfField, hfV.scale, hm[0]) + hfPicLayer(st, fk + 'ooter' as HfField, hfV.scale, hm[1])}${hdrTxt && !o.noHf ? hf(hdrTxt, 'hdr') : ''}${ftrTxt && !o.noHf ? hf(ftrTxt, 'ftr') : ''}
<div class="po-sheet-body" style="justify-content:${st.centerH ? 'center' : 'flex-start'};align-items:${st.centerV ? 'center' : 'flex-start'}">
<div class="po-grid-wrap" style="zoom:${lay.scale};width:${widthOf}px"><table class="po-grid${st.gridlines && !st.draft ? ' lines' : ''}" style="width:${widthOf}px;font-family:'${(sd.defFont?.name ?? 'Arial').replace(/'/g, '')}', Arial, 'PO Symbols', sans-serif;font-size:${sd.defFont?.size ?? 11}pt">${colgroup}<tbody>${head}${body}</tbody></table>${objs.join('')}</div></div></div>`;
}

/** Đầu trang, chân trang của trang thứ nth trong trang tính (số trang in pageNo): trang đầu khác, chẵn lẻ khác như Excel */
export function pickHf(st: SheetData['setup'], nth: number, pageNo: number): [string, string] {
  if (st.hfFirst && nth === 1) return [st.firstHeader ?? '', st.firstFooter ?? ''];
  if (st.hfOddEven && pageNo % 2 === 0) return [st.evenHeader ?? '', st.evenFooter ?? ''];
  return [st.header, st.footer];
}
/** Trang "Ghi chú" in cuối trang tính (Thiết lập trang › Trang tính › Ghi chú: Cuối trang tính) */
function notesPage(sd: SheetData): string | null {
  const list = Object.keys(sd.cells).filter((a) => sd.cells[a].note).sort((a, b) => { const p = parseAddr(a)!, q = parseAddr(b)!; return p[0] - q[0] || p[1] - q[1]; });
  if (!list.length) return null;
  const st = sd.setup;
  return `<div class="po-sheet po-notes" style="padding:${st.margins[0]}cm ${st.margins[1]}cm ${st.margins[2]}cm ${st.margins[3]}cm">${list.map((a) => `<p><b>Ô: ${a}</b><br>Ghi chú: ${escH(sd.cells[a].note ?? '')}</p>`).join('')}</div>`;
}
/** Toàn bộ trang in của một hoặc nhiều trang tính */
export function sheetPrintPages(book: Book, sheets: SheetData[], indexes: number[], hiddenOf: (si: number) => Set<number>, file?: string): { pages: string[]; pw: number; ph: number; count: number; sizes: [number, number][] } {
  type Item = { si: number; pg?: SheetPage; notes?: string; pw: number; ph: number; nth: number };
  const all: Item[] = indexes.flatMap((si) => {
    const lay = layoutPages(sheets[si], hiddenOf(si));
    const items: Item[] = lay.pages.map((pg, i) => ({ si, pg, pw: lay.pw, ph: lay.ph, nth: i + 1 }));
    const np = sheets[si].setup.comments === 'end' ? notesPage(sheets[si]) : null;
    if (np) items.push({ si, notes: np, pw: lay.pw, ph: lay.ph, nth: items.length + 1 });
    return items;
  });
  const first = all[0] ?? { pw: 210, ph: 297 };
  // Số trang: "Số trang đầu tiên" của trang tính (Tự động = nối tiếp, bắt đầu từ 1)
  let no = 0;
  const pages = all.map((x) => {
    const fp = sheets[x.si].setup.firstPage;
    no = x.nth === 1 && fp && !isNaN(+fp) && fp.trim() !== '' ? +fp : no + 1;
    return x.notes ?? pageHtml({ book, sheets, si: x.si, sd: sheets[x.si], pg: x.pg!, pageNo: no, pages: all.length, file, hidden: hiddenOf(x.si), nth: x.nth });
  });
  // mỗi trang tính in theo khổ giấy, hướng của chính nó (như Excel in cả sổ): kích thước từng trang kèm theo
  return { pages, pw: first.pw, ph: first.ph, count: all.length, sizes: all.map((x) => [x.pw, x.ph] as [number, number]) };
}
