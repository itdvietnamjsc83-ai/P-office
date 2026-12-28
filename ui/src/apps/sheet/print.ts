/* =====================================================================
   Chia trang in và dựng HTML trang in của P.Office Sheet theo thiết lập
   trang thật: khổ giấy, hướng, lề, độ rộng cột/chiều cao hàng thực tế,
   vùng in, hàng tiêu đề lặp lại, ngắt trang thủ công, co giãn vừa trang,
   đầu/chân trang có mã, đường lưới, tiêu đề hàng/cột, biểu đồ và ảnh.
   Dùng chung cho bản xem trước (Tệp › In) và tài liệu in/PDF.
   ===================================================================== */
import { addr, colName, display, getValue, parseAddr, XL_COLS, XL_ROWS, type Book } from '../formula';
import { chartSvg } from '../writer/chart';
import { cfAt, cfContext, cfCss, cssText, prepareCf, type CfCtx } from './cf';
import { sheetTableCell, tablesOf, tsCssText } from './table-style';
import { CW, PAPER_MM, RH, cellsExtent, scaleOf, type SheetData, type Style, type Cell, colStyleOf } from './model';
import { fitNumber } from './fit';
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

const cw = (sd: SheetData, c: number) => sd.colW?.[c] ?? sd.defColW ?? CW;
const rh = (sd: SheetData, r: number) => sd.rowH?.[r] ?? sd.defRowH ?? RH;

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
    let c = 0, acc = 0; while (c < 500 && acc + cw(sd, c) < x) { acc += cw(sd, c); c++; }
    let r = 0, accY = 0; while (r < 5000 && accY + rh(sd, r) < y) { accY += rh(sd, r); r++; }
    mr = Math.max(mr, r); mc = Math.max(mc, c);
  };
  sd.charts?.forEach((ch) => { if (!ch.hidden) extend(ch.x - HEAD_W + ch.spec.w, ch.y - HEAD_H + ch.spec.h); });
  sd.pics?.forEach((p) => { if (p.src && !p.hidden) extend(p.x + p.w, p.y + p.h); });
  if (mr < 0) { mr = 0; mc = 0; }
  return { r0: 0, c0: 0, r1: mr, c1: mc };
}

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
  scale = Math.max(0.1, Math.round(scale * 1000) / 1000);
  const chunk = (list: number[], size: (i: number) => number, lim: number, breaks: number[] | undefined, limFirst = lim): number[][] => {
    const out: number[][] = []; let cur: number[] = []; let acc = 0;
    for (const i of list) {
      const s = size(i);
      if (cur.length && (acc + s > (out.length ? lim : limFirst) + 0.5 || breaks?.includes(i))) { out.push(cur); cur = []; acc = 0; }
      cur.push(i); acc += s;
    }
    if (cur.length) out.push(cur);
    return out.length ? out : [[]];
  };
  for (let it = 0; it < 40; it++) {
    for (const p of parts) {
      const { cols, rows, titleRows, titleCols, titleW, titleH } = p;
      const limW = usableW / scale - headW - titleW, limH = usableH / scale - headH - titleH;
      // chế độ Vừa n × m trang bỏ qua ngắt trang thủ công (như Excel)
      // trang/cột đầu đã chứa sẵn hàng/cột tiêu đề thì không phải chừa chỗ lặp
      const firstHasT = rows.length > 0 && titleRows.length > 0 && rows[0] <= titleRows[titleRows.length - 1];
      const firstHasTc = cols.length > 0 && titleCols.length > 0 && cols[0] <= titleCols[titleCols.length - 1];
      p.colChunks = chunk(cols, (c) => cw(sd, c), limW, sc.kind === 'fit' ? undefined : sd.breaks?.cols, firstHasTc ? limW + titleW : limW);
      p.rowChunks = chunk(rows, (r) => rh(sd, r), limH, sc.kind === 'fit' ? undefined : sd.breaks?.rows, firstHasT ? limH + titleH : limH);
    }
    // vừa n trang: chỗ cắt theo ranh giới cột/hàng có thể sinh thêm trang → thu nhỏ dần tới khi vừa (như Excel)
    if (sc.kind !== 'fit' || ((!sc.w || parts.every((p) => p.colChunks.length <= sc.w)) && (!sc.h || parts.reduce((a, p) => a + p.rowChunks.length, 0) <= Math.max(sc.h, parts.length))) || scale <= 0.1) break;
    scale = Math.max(0.1, Math.round(scale * 0.97 * 1000) / 1000);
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
/** Kiểu ô → CSS nội tuyến (giống lưới trên màn hình) */
export function styleCss(s: Style | undefined, numeric: boolean, err = false): string {
  const out: string[] = [];
  if (s?.b) out.push('font-weight:700'); if (s?.i) out.push('font-style:italic');
  const deco = objCss(textDeco(s)); if (deco) out.push(deco);
  if (s?.fill) out.push(`background:${s.fill}`); const img = cellBgImage(s); if (img) out.push(`background-image:${img}`);
  if (s?.color) out.push(`color:${s.color}`);
  if (s?.font) out.push(`font-family:'${s.font}','PO Symbols'`); if (s?.size) out.push(`font-size:${s.size}pt`);
  if (s?.valign) out.push(`vertical-align:${s.valign === 'justify' ? 'top' : s.valign === 'dist' ? 'middle' : s.valign}`);
  const a = s?.align;
  out.push(`text-align:${a === 'ca' ? 'center' : a === 'fill' ? 'left' : a === 'dist' ? 'justify;text-align-last:justify' : a ?? (numeric ? 'right' : err ? 'center' : 'left')}`);
  if (s?.wrap || a === 'justify' || a === 'dist') out.push('white-space:normal;word-break:break-word');
  if (s?.indent) out.push(`${a === 'right' ? 'padding-right' : 'padding-left'}:${2 + s.indent * 8}px`);
  if (s?.dir) out.push(`direction:${s.dir}`);
  if (s?.shrink) out.push('font-size:smaller');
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
export interface PageHtmlOpts { book: Book; si: number; sd: SheetData; pg: SheetPage; pageNo: number; pages: number; file?: string; hidden?: Set<number>; /** thứ tự trang trong trang tính (1 = trang đầu) */ nth?: number; /** không vẽ đầu/chân trang (dạng xem Bố cục trang tự vẽ phần sửa được) */ noHf?: boolean }
/** HTML một trang in (đặt trong .po-page có kích thước pw×ph mm) */
export function pageHtml(o: PageHtmlOpts): string {
  const { book, si, sd, pg } = o;
  const st = sd.setup;
  const lay = layoutPages(sd, o.hidden);
  const rows = [...pg.titleRows, ...pg.rowList];
  const cols = [...(pg.titleCols ?? []), ...pg.colList];
  const colSet = new Set(cols), rowSet = new Set(rows);
  const covered = new Set<string>();
  sd.merges?.forEach((m) => { for (let r = m.r0; r <= m.r1; r++) for (let c = m.c0; c <= m.c1; c++) if (r !== m.r0 || c !== m.c0) covered.add(addr(r, c)); });
  const mergeAt = (r: number, c: number) => sd.merges?.find((m) => m.r0 === r && m.c0 === c);
  const widthOf = cols.reduce((a, c) => a + cw(sd, c), 0) + (st.headings ? HEAD_W : 0);
  const colgroup = `<colgroup>${st.headings ? `<col style="width:${HEAD_W}px">` : ''}${cols.map((c) => `<col style="width:${cw(sd, c)}px">`).join('')}</colgroup>`;
  const head = st.headings ? `<tr style="height:${HEAD_H}px"><th></th>${cols.map((c) => `<th>${colName(c)}</th>`).join('')}</tr>` : '';
  const cf = cfOf(book, si, sd);
  const hasTables = tablesOf(sd).length > 0;
  const colCell = (c: number): Cell | undefined => { const s = colStyleOf(sd, c); return s ? { v: '', s } : undefined; }; // ô trống: định dạng mặc định của cột
  const body = rows.map((r) => {
    const tds = cols.map((c) => {
      const a = addr(r, c);
      if (covered.has(a)) return '';
      const cell = sd.cells[a] ?? colCell(c);
      let d = display(book, si, a, cell?.s?.fmt);
      const mg = mergeAt(r, c);
      // số/ngày có định dạng không vừa cột → #### như trên lưới (và như Excel in ra)
      if (d.num && d.text && !mg && !cell?.s?.shrink) { const t = fitNumber(d.text, cw(sd, c), cell?.s); if (t !== d.text) d = { ...d, text: t }; }
      let span = '';
      if (mg) {
        let rs = 0, cs = 0; for (let rr = mg.r0; rr <= mg.r1; rr++) if (rowSet.has(rr)) rs++; for (let c2 = mg.c0; c2 <= mg.c1; c2++) if (colSet.has(c2)) cs++;
        span = `${rs > 1 ? ` rowspan="${rs}"` : ''}${cs > 1 ? ` colspan="${cs}"` : ''}`;
      }
      const next = sd.cells[addr(r, c + 1)];
      const spill = !d.num && !cell?.s?.wrap && d.text.length > 0 && !mg && (!next || !next.v) ? 'overflow:visible;position:relative;z-index:1' : 'overflow:hidden';
      const shown = d.err && st.errorsAs && st.errorsAs !== 'displayed' ? { blank: '', dash: '--', NA: '#N/A' }[st.errorsAs] : d.text;
      let txt = cell?.s?.fmt === 'checkbox' ? (d.text === 'TRUE' || d.text === '1' ? '☑' : '☐') : escH(shown);
      // lấp đầy (*x của mã kế toán): phần trước căn trái, phần sau căn phải; Lặp đầy; xoay chữ, chỉ số trên/dưới
      if (shown === d.text && d.star !== undefined) txt = `<span class="nf-star"><span>${escH(d.text.slice(0, d.star))}</span><span>${escH(d.text.slice(d.star))}</span></span>`;
      else if (cell?.s?.align === 'fill' && d.text) txt = escH(d.text.repeat(Math.max(1, Math.floor((cw(sd, c) - 6) / Math.max(4, d.text.length * 7)))));
      const inner = innerTextCss(cell?.s);
      if (inner) txt = `<span style="${objCss(inner)}">${txt}</span>`;
      const cx = cf ? cfAt(cf.prep, r, c, cf.ctx) : null;
      // kiểu bảng nằm dưới định dạng trực tiếp của ô (khai báo sau đè khai báo trước), định dạng có điều kiện nằm trên cùng
      const ts = hasTables ? sheetTableCell(sd, r, c) : null;
      const cfS = cx ? ';' + cssText(cfCss(cx, cell?.s?.fill ?? ts?.fill)) : '';
      const ico = cx?.icon ? `<span class="cf-ico">${cx.icon}</span>` : '';
      // ô xuống dòng: chữ nhiều hơn chiều cao hàng bị cắt như Excel (hàng in không giãn theo chữ)
      if (cell?.s?.wrap && !cell.s.rot && !mg && d.text) txt = `<span class="wrap-clip" style="display:block;overflow:hidden;max-height:${Math.max(0, rh(sd, r) - 1)}px">${txt}</span>`;
      return `<td${span} style="${ts ? tsCssText(ts) + ';' : ''}${styleCss(cell?.s, d.num, d.err)};${d.color ? `color:${d.color};` : ''}${spill}${cfS}">${ico}${cx?.hideValue ? '' : txt}</td>`;
    }).join('');
    return `<tr style="height:${rh(sd, r)}px">${st.headings ? `<th>${r + 1}</th>` : ''}${tds}</tr>`;
  }).join('');
  // đối tượng nổi: biểu đồ, ảnh – theo px lưới, cắt theo vùng trang
  let X0 = 0; for (let c = 0; c < (pg.colList[0] ?? 0); c++) X0 += cw(sd, c);
  const titleW = (pg.titleCols ?? []).reduce((a, c) => a + cw(sd, c), 0);
  let Y0 = 0; for (let r = 0; r < (pg.rowList[0] ?? 0); r++) if (!o.hidden?.has(r)) Y0 += rh(sd, r);
  const pageW = widthOf - (st.headings ? HEAD_W : 0) - titleW, pageH = rows.reduce((a, r) => a + rh(sd, r), 0);
  const offX = (st.headings ? HEAD_W : 0) + titleW, offY = (st.headings ? HEAD_H : 0) + pg.titleRows.reduce((a, r) => a + rh(sd, r), 0);
  const objs: string[] = [];
  const place = (x: number, y: number, w: number, h: number, inner: string) => {
    const lx = x - X0, ly = y - Y0;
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
    sd.charts?.forEach((ch) => !ch.hidden && place(ch.x - HEAD_W, ch.y - HEAD_H, ch.spec.w, ch.spec.h, chartSvg(live(ch))));
    sd.pics?.forEach((p) => { if (p.src && !p.hidden) place(p.x, p.y, p.w, p.h, `<img src="${p.src}" alt="${escH(p.name ?? '')}" style="width:100%;height:100%;object-fit:fill">`); });
  }
  const hfV = { page: o.pageNo, pages: o.pages, tab: sd.name, file: o.file, scale: st.hfScale !== false ? lay.scale : 1 };
  const hf = (s: string, cls: string) => { const [l, c, r] = splitHf(s).map((x) => hfHtml(x, hfV)); return `<div class="po-hf ${cls}" style="${hfPos(cls)}"><span>${l}</span><span>${c}</span><span>${r}</span></div>`; };
  // đầu/chân trang theo trang đầu khác / chẵn lẻ khác; vị trí theo Lề › Đầu trang, Chân trang; căn theo lề; co giãn theo tài liệu
  const [hdrTxt, ftrTxt] = pickHf(st, o.nth ?? 1, o.pageNo);
  const hm = st.hfMargins ?? [0.76, 0.76];
  const hfPos = (cls: string) => [cls === 'hdr' ? `top:${hm[0]}cm` : `bottom:${hm[1]}cm`, st.hfAlign === false ? 'left:1.8cm;right:1.8cm' : '', `font-size:${Math.max(5, 11 * (st.hfScale !== false ? lay.scale : 1)).toFixed(1)}pt`, `font-family:'${(sd.defFont?.name ?? 'Arial').replace(/'/g, '')}', Arial, 'PO Symbols', sans-serif`].filter(Boolean).join(';');
  const pad = `${st.margins[0]}cm ${st.margins[1]}cm ${st.margins[2]}cm ${st.margins[3]}cm`;
  const cls = ['po-sheet', st.blackWhite ? 'bw' : '', st.draft ? 'draft' : ''].filter(Boolean).join(' ');
  return `<div class="${cls}" style="padding:${pad};--ml:${st.margins[3]}cm;--mr:${st.margins[1]}cm">${hdrTxt && !o.noHf ? hf(hdrTxt, 'hdr') : ''}${ftrTxt && !o.noHf ? hf(ftrTxt, 'ftr') : ''}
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
    return x.notes ?? pageHtml({ book, si: x.si, sd: sheets[x.si], pg: x.pg!, pageNo: no, pages: all.length, file, hidden: hiddenOf(x.si), nth: x.nth });
  });
  // mỗi trang tính in theo khổ giấy, hướng của chính nó (như Excel in cả sổ): kích thước từng trang kèm theo
  return { pages, pw: first.pw, ph: first.ph, count: all.length, sizes: all.map((x) => [x.pw, x.ph] as [number, number]) };
}
