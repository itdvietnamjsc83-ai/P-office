/* Dán vùng đã chép trong Sheet: mọi kiểu dán (Dán đặc biệt) dùng chung một đường, lặp đầy vùng đích đã chọn như Excel. */
import { isDt } from './data-table';
import { addr, moveRefs, shiftFormula, transposeFormula, type MoveOp } from '../formula';
import { cfPaste } from './cf';
import { coveredCells, touches } from './drag-fill';
import type { CF, Cell, Rect, SheetData, Style, Thread, Valid } from './model';
import { validPaste } from './valid';
import type { InClip } from './clip';

const isNum = (v: string) => v.trim() !== '' && !isNaN(Number(v));
export type Clip = {
  rect: Rect; sheet: number; /** tên trang nguồn: chèn, xóa, dời trang tính sau khi chép vẫn lấy đúng trang */ name: string; cut: boolean;
  cells: (Cell | undefined)[][]; /** hàng nguồn của từng hàng đã chép (bỏ hàng ẩn vì lọc) */ rows: number[]; /** cột nguồn của từng cột đã chép */ cols: number[];
  merges: Rect[]; valid: Valid[]; cf?: CF[]; /** còn đường viền chạy, Enter dán được: từ lúc chép tới lần sửa kế tiếp */ live?: boolean;
  /** chép ở sổ khác (tab khác, cửa sổ khác): giá trị đã tính, độ rộng cột đi kèm vì không có sổ nguồn để hỏi */ far?: Far;
};
export type Far = { id: string; /** sổ nguồn; các cửa sổ của cùng một sổ có cùng mã */ book: string; vals: unknown[][]; colW: (number | undefined)[]; font: { name: string; size: number }; /** sổ nguồn, để Dán liên kết */ link?: { name: string; id: string; path?: string; sheet: string } };
/** Bản chép mang sang sổ khác: công thức chỉ trỏ trong chính trang đó thì giữ; công thức trỏ sang trang khác, tên vùng, bảng của sổ nguồn thì đổi thành giá trị */
export function toFar(c: Clip, f: Omit<Far, 'vals'>, val: (i: number, j: number) => unknown, names: string[]): Clip {
  const nm = names.length ? new RegExp('(^|[^\\w.])(' + names.map((n) => n.replace(/^.*!/, '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|') + ')(?![\\w.(])', 'i') : null;
  const out = (v: string) => { const t = v.replace(/"(?:[^"]|"")*"/g, '""'); return /[![]/.test(t) || !!nm?.test(t); };
  const vals = c.cells.map((r, i) => r.map((x, j) => (x?.v ? (x.v.startsWith('=') ? val(i, j) : typed(x)) : '')));
  return { ...c, sheet: -1, name: '\u0000', far: { ...f, vals }, cells: c.cells.map((r, i) => r.map((x, j) => (x?.v.startsWith('=') && out(x.v) ? { ...x, v: asText(vals[i][j]), cv: undefined, arr: undefined } : x))) };
}
/** nội dung gõ của ô không có công thức → giá trị: số là số, chữ bỏ dấu ' ở đầu */
const typed = (x: Cell): unknown => (x.v.startsWith("'") ? x.v.slice(1) : x.s?.fmt !== 'text' && isNum(x.v) ? Number(x.v) : x.v);
/** gốc giả của vùng chép từ chương trình khác: đủ xa mép để công thức tương đối trỏ lên trên, sang trái vẫn đúng */
export const OUT_AT: [number, number] = [400000, 8000];
/** Vùng ô chép từ chương trình khác (Excel, Google Sheets, bảng Word…) → bản chép, để dán được theo mọi kiểu như vùng chép trong Sheet */
export function outClip(x: InClip, font: Far['font']): Clip {
  const H = x.cells.length, W = x.cells[0]?.length ?? 0, [r, c] = OUT_AT;
  return { rect: { r0: r, c0: c, r1: r + H - 1, c1: c + W - 1 }, sheet: -1, name: '\u0000', cut: false, cells: x.cells, rows: x.cells.map((_, i) => r + i), cols: Array.from({ length: W }, (_, j) => c + j),
    merges: x.merges.map((m) => ({ r0: m.r0 + r, c0: m.c0 + c, r1: m.r1 + r, c1: m.c1 + c })), valid: [],
    far: { id: 'out', book: '', vals: x.cells.map((q) => q.map((k) => (k?.v ? typed(k) : ''))), colW: x.colW ?? [], font } };
}
/** phông mặc định của sổ nguồn khác sổ này: ghi phông vào ô để chữ hiện như ở nguồn */
export const farFont = (c: Clip, here: { name: string; size: number }): Clip => {
  const f = c.far!.font; if (f.name === here.name && f.size === here.size) return c;
  return { ...c, cells: c.cells.map((r) => r.map((x) => (x?.v ? { ...x, s: { ...x.s, font: x.s?.font ?? f.name, size: x.s?.size ?? f.size } } : x))) };
};
/** fnum, vnum: công thức / giá trị kèm định dạng số; vfmt: giá trị kèm định dạng nguồn; noborder: tất cả trừ viền; keepw: tất cả kèm độ rộng cột; link: công thức trỏ về ô nguồn */
export type PasteWhat = 'all' | 'formulas' | 'fnum' | 'values' | 'vnum' | 'vfmt' | 'formats' | 'noborder' | 'keepw' | 'notes' | 'valid' | 'widths' | 'link';
export type PasteOp = 'none' | 'add' | 'sub' | 'mul' | 'div';
export type PSpec = { what: PasteWhat; op: PasteOp; skipBlanks: boolean; transpose: boolean };
export const spec = (what: PasteWhat, more: Partial<PSpec> = {}): PSpec => ({ what, op: 'none', skipBlanks: false, transpose: false, ...more });

const has = (l: PasteWhat[], w: PasteWhat) => l.includes(w);
const FULL: PasteWhat[] = ['all', 'noborder', 'keepw'], STYLE: PasteWhat[] = [...FULL, 'formats', 'vfmt'], VALUE: PasteWhat[] = ['values', 'vnum', 'vfmt'];
export const writesValue = (w: PasteWhat) => has(FULL, w) || has(VALUE, w) || w === 'formulas' || w === 'fnum' || w === 'link';

/** vùng đích thật: rows, cols là từng hàng, cột sẽ được ghi (chiều dài là bội của vùng chép h × w) */
export type Dest = { box: Rect; rows: number[]; cols: number[] };
/** Vùng đích chọn sẵn là bội số của vùng chép thì lặp cho đầy (chép 1 ô, chọn 10 ô: ghi cả 10), không thì dán một lần từ góc trên trái.
    limit: chọn cả cột, cả hàng thì chỉ lặp tới hàng, cột cuối có dữ liệu; hidden: chép một hàng dán vào vùng đang lọc thì bỏ hàng ẩn */
export function destOf(x: Rect, h: number, w: number, limit?: { rows: number; cols: number; lastR: number; lastC: number }, hidden?: (r: number) => boolean): Dest {
  const r1 = limit && x.r0 === 0 && x.r1 >= limit.rows - 1 ? Math.max(h - 1, limit.lastR) : x.r1, c1 = limit && x.c0 === 0 && x.c1 >= limit.cols - 1 ? Math.max(w - 1, limit.lastC) : x.c1;
  const whole = r1 !== x.r1 || c1 !== x.c1, n1 = r1 - x.r0 + 1, n2 = c1 - x.c0 + 1;
  const fits = whole || ((n1 === 1 || n1 % h === 0) && (n2 === 1 || n2 % w === 0));
  const H = fits ? Math.max(1, Math.floor(n1 / h)) * h : h, W = fits ? Math.max(1, Math.floor(n2 / w)) * w : w;
  let rows = Array.from({ length: H }, (_, i) => x.r0 + i); const cols = Array.from({ length: W }, (_, j) => x.c0 + j);
  if (h === 1 && H > 1 && hidden) { const v = rows.filter((r) => !hidden(r)); if (v.length) rows = v; }
  return { rows, cols, box: { r0: rows[0], c0: x.c0, r1: rows[rows.length - 1], c1: x.c0 + W - 1 } };
}

const noBorder = (s: Style): Style => { const { bt: _1, bb: _2, bl: _3, br: _4, btC: _5, bbC: _6, blC: _7, brC: _8, dgU: _9, dgD: _a, dgC: _b, ...rest } = s; return rest; };
const withFmt = (s: Style | undefined, fmt: string | undefined): Style | undefined => { const { fmt: _f, ...rest } = s ?? {}; const n: Style = fmt ? { ...rest, fmt } : rest; return Object.keys(n).length ? n : undefined; };
/** kết quả đã tính → nội dung gõ vào ô; chữ trông như số hoặc công thức giữ là chữ */
const asText = (v: unknown) => (typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? String(v) : v && (String(v).startsWith('=') || isNum(String(v))) ? "'" + String(v) : String(v ?? ''));

export type PasteCtx = {
  /** giá trị đã tính của ô chép thứ (i, j) */ val: (i: number, j: number) => unknown;
  /** cắt – dán: tham chiếu trong ô đi theo chỗ mới */ mv?: MoveOp | null;
  /** độ rộng cột nguồn thứ j */ width: (j: number) => number | undefined;
  /** nhận xét dán ra bản mới có mã riêng */ thread: (t: Thread) => Thread;
};
/** Dán vùng chép vào một vùng đích của trang S */
export function pasteInto(S: SheetData, clip: Clip, d: Dest, o: PSpec, ctx: PasteCtx) {
  const H = clip.cells.length, W = clip.cells[0].length, h = o.transpose ? W : H, w = o.transpose ? H : W, { box } = d, what = o.what;
  if (what === 'widths' || what === 'keepw') {
    S.colW = { ...(S.colW ?? {}) };
    if (!o.transpose) d.cols.forEach((c, k) => { const x = ctx.width(k % W); if (x) S.colW![c] = x; else delete S.colW![c]; });
    if (what === 'widths') return;
  }
  const src: Rect = { r0: clip.rect.r0, c0: clip.rect.c0, r1: clip.rect.r0 + H - 1, c1: clip.rect.c0 + W - 1 };
  if ((has(FULL, what) || what === 'valid') && clip.valid.length && !o.transpose) { const n = validPaste(S.valid, clip.valid, src, box); if (n.length) S.valid = n; else delete S.valid; }
  if (what === 'valid') return;
  const shape = has(STYLE, what) && o.op === 'none';
  if (has(STYLE, what) && !o.transpose && (clip.cf?.length || S.cf?.length)) { const n = cfPaste(S.cf, clip.cf ?? [], src, box); if (n.length || S.cf) S.cf = n; }
  // dán kèm định dạng thì ô gộp theo vùng chép; chỉ dán nội dung thì giữ ô gộp của đích và chỉ ghi vào ô góc
  const skip = shape ? null : coveredCells(S.merges, box);
  if (shape && (S.merges?.length || clip.merges.length)) {
    S.merges = (S.merges ?? []).filter((m) => !touches(m, box));
    for (let R = 0; R < d.rows.length; R += h) for (let C = 0; C < d.cols.length; C += w) clip.merges.forEach((m) => {
      const a = m.r0 - src.r0, b = m.r1 - src.r0, p = m.c0 - src.c0, q = m.c1 - src.c0, [y0, y1, x0, x1] = o.transpose ? [p, q, a, b] : [a, b, p, q];
      S.merges!.push({ r0: d.rows[R] + y0, r1: d.rows[R] + y1, c0: d.cols[C] + x0, c1: d.cols[C] + x1 });
    });
    if (!S.merges.length) delete S.merges;
  }
  const single = H === 1 && W === 1, home = clip.name === S.name ? '' : `'${clip.name.replace(/'/g, "''")}'!`;
  d.rows.forEach((r, y) => d.cols.forEach((c, x) => {
    const a = addr(r, c); if (skip?.has(a)) return;
    const [i, j] = o.transpose ? [x % w, y % h] : [y % h, x % w], cell = clip.cells[i][j], at: [number, number] = [clip.rows[i], clip.cols[j]];
    if (o.skipBlanks && !cell?.v && what !== 'formats') return;
    if (!cell && what !== 'link') {
      if (has(FULL, what) && o.op === 'none') delete S.cells[a];
      else if (S.cells[a]) { if (has(STYLE, what)) delete S.cells[a].s; if (o.op === 'none' && writesValue(what)) { S.cells[a].v = ''; delete S.cells[a].cv; delete S.cells[a].arr; } }
      return;
    }
    const cur: Cell = S.cells[a] ?? { v: '' };
    if (writesValue(what)) {
      const raw = cell?.v ?? '';
      if (o.op !== 'none') cur.v = combine(cur.v, raw ? Number(ctx.val(i, j)) : 0, !!raw, o.op);
      else if (what === 'link') cur.v = `=${home}${single ? addr(...at).replace(/([A-Z]+)(\d+)/, '$$$1$$$2') : addr(...at)}`;
      else if (has(VALUE, what) || isDt(raw)) cur.v = raw ? asText(ctx.val(i, j)) : '';
      else cur.v = ctx.mv ? moveRefs(raw, ctx.mv.sheet, ctx.mv, ctx.mv.to) : o.transpose ? transposeFormula(raw, at, [r, c]) : shiftFormula(raw, r - at[0], c - at[1]);
      delete cur.cv; delete cur.arr;
    }
    if (has(STYLE, what)) { if (cell?.s) cur.s = what === 'noborder' ? noBorder(cell.s) : { ...cell.s }; else delete cur.s; }
    else if (what === 'fnum' || what === 'vnum') { const s = withFmt(cur.s, cell?.s?.fmt); if (s) cur.s = s; else delete cur.s; }
    if (has(FULL, what) || what === 'notes') {
      if (cell?.note) { cur.note = cell.note; delete cur.cmt; } else if (cell?.cmt) { cur.cmt = clip.cut ? cell.cmt : ctx.thread(cell.cmt); delete cur.note; }
      if (what !== 'notes' && cell?.link) cur.link = cell.link;
    }
    S.cells[a] = cur;
  }));
}
/** phép tính với ô đích: ô trống tính như 0; chữ, lỗi không tính được thì giữ nguyên ô đích */
function combine(cur: string, n: number, filled: boolean, op: PasteOp): string {
  if (isNaN(n) || (cur === '' && !filled)) return cur;
  const base = cur || '0';
  if (base.startsWith('=')) return `=(${base.slice(1)})${{ add: '+', sub: '-', mul: '*', div: '/', none: '' }[op]}${n < 0 ? `(${n})` : n}`;
  if (!isNum(base)) return cur;
  const x = Number(base); return op === 'div' && !n ? '#DIV/0!' : String(op === 'add' ? x + n : op === 'sub' ? x - n : op === 'mul' ? x * n : x / n);
}
