/* Kiểu bảng và kiểu PivotTable do người dùng tạo (Kiểu bảng mới…, Kiểu PivotTable mới…): tên thành phần, đổi qua lại với hộp Định dạng ô,
   lớp kiểu của báo cáo PivotTable, đọc và ghi <tableStyles> trong styles.xml. */
import type { BorderK, Rect, SheetData, Style, TsDef } from './model';
import { TABLE_STYLE_DATA, type TsColor, type TsDxf } from './table-styles-data';
import { themeHex } from './theme';
import type { BorderInit, BorderPos, FormatResult } from './format-dialog';

export type ElKey = string;
export const TABLE_ELS: [ElKey, string][] = [
  ['wholeTable', 'Toàn bảng'], ['headerRow', 'Hàng tiêu đề'], ['totalRow', 'Hàng tổng'], ['firstColumn', 'Cột đầu'], ['lastColumn', 'Cột cuối'],
  ['firstRowStripe', 'Sọc hàng thứ nhất'], ['secondRowStripe', 'Sọc hàng thứ hai'], ['firstColumnStripe', 'Sọc cột thứ nhất'], ['secondColumnStripe', 'Sọc cột thứ hai'],
  ['firstHeaderCell', 'Ô tiêu đề đầu'], ['lastHeaderCell', 'Ô tiêu đề cuối'], ['firstTotalCell', 'Ô tổng đầu'], ['lastTotalCell', 'Ô tổng cuối'],
];
export const PIVOT_ELS: [ElKey, string][] = [
  ['wholeTable', 'Toàn bảng'], ['pageFieldLabels', 'Nhãn trường lọc'], ['pageFieldValues', 'Giá trị trường lọc'], ['headerRow', 'Hàng tiêu đề'], ['firstHeaderCell', 'Ô tiêu đề đầu'], ['firstColumn', 'Cột đầu'],
  ['firstSubtotalRow', 'Hàng tổng phụ 1'], ['firstRowSubheading', 'Tiêu đề hàng phụ 1'], ['totalRow', 'Hàng tổng cộng'], ['lastColumn', 'Cột tổng cộng'],
  ['firstRowStripe', 'Sọc hàng thứ nhất'], ['secondRowStripe', 'Sọc hàng thứ hai'], ['firstColumnStripe', 'Sọc cột thứ nhất'], ['secondColumnStripe', 'Sọc cột thứ hai'],
];
export const isStripe = (k: ElKey) => /Stripe$/.test(k);
/** kiểu tự tạo của sổ (lưu chung ở mọi trang tính) */
export const tsDefs = (book: SheetData[]) => book.find((s) => s.tstyles?.length)?.tstyles ?? [];
/** phần kiểu dùng chung cho trang tính mới của sổ */
export const tsShared = (b: SheetData[]): Partial<SheetData> => { const d = tsDefs(b), a = b[0]; return { ...(d.length ? { tstyles: d } : {}), ...(a?.defTs ? { defTs: a.defTs } : {}), ...(a?.defPvs ? { defPvs: a.defPvs } : {}) }; };
export const elsOf = (name: string | undefined, defs?: TsDef[]): Record<string, TsDxf> | undefined =>
  (name ? defs?.find((d) => d.name.toLowerCase() === name.toLowerCase())?.el ?? TABLE_STYLE_DATA[name] : undefined);
export const colHex = (c: TsColor, theme?: string[]) => (typeof c === 'string' ? c : themeHex(c[0], c[1] ?? 0, theme));
export const hasFmt = (d?: TsDxf) => !!d && Object.keys(d).some((k) => k !== 'n');

/* ---------- đổi qua lại với hộp Định dạng ô ---------- */
const SIDE: [BorderPos, 't' | 'b' | 'l' | 'r' | 'h' | 'v'][] = [['top', 't'], ['bottom', 'b'], ['left', 'l'], ['right', 'r'], ['insideH', 'h'], ['insideV', 'v']];
export function dxfToStyle(d: TsDxf | undefined, theme?: string[]): { s: Style; borders: BorderInit } {
  const s: Style = {}, borders: BorderInit = {};
  if (d?.f) s.fill = colHex(d.f, theme); if (d?.c) s.color = colHex(d.c, theme);
  if (d?.b) s.b = true; if (d?.i) s.i = true; if (d?.u) s.u = true; if (d?.s) s.strike = true;
  for (const [pos, k] of SIDE) { const v = d?.bd?.[k]; borders[pos] = v ? { k: v[0] as BorderK, c: colHex(v[1], theme) } : null; }
  return { s, borders };
}
export function dxfFrom(old: TsDxf | undefined, r: FormatResult): TsDxf | undefined {
  const o: TsDxf = { ...old }, s = r.style, D = new Set(r.dirty);
  if (D.has('fill')) { if (s.fill) o.f = s.fill; else delete o.f; }
  if (D.has('color')) { if (s.color) o.c = s.color; else delete o.c; }
  for (const [k, on] of [['b', s.b], ['i', s.i], ['u', s.u], ['s', s.strike]] as const) if (D.has(k === 's' ? 'strike' : k)) { if (on) o[k] = 1; else delete o[k]; }
  const bd = { ...o.bd };
  for (const [pos, k] of SIDE) if (pos in r.borders) { const v = r.borders[pos]; if (v) bd[k] = [v.k, v.c ?? '#000000']; else delete bd[k]; }
  if (Object.keys(bd).length) o.bd = bd; else delete o.bd;
  return Object.keys(o).length ? o : undefined;
}
export function dxfDesc(d: TsDxf | undefined, theme?: string[]): string {
  if (!hasFmt(d)) return 'Chưa đặt định dạng';
  return [d!.b ? 'Đậm' : '', d!.i ? 'Nghiêng' : '', d!.u ? 'Gạch chân' : '', d!.s ? 'Gạch ngang' : '', d!.c ? `màu chữ ${colHex(d!.c, theme)}` : '', d!.f ? `nền ${colHex(d!.f, theme)}` : '', d!.bd ? 'có viền' : ''].filter(Boolean).join(', ');
}

/* ---------- lớp kiểu của báo cáo PivotTable ---------- */
export type PvLine = 'sub' | 'head' | 'item' | 'grand';
/** hình học của báo cáo: hàng tiêu đề top..top+heads−1, thân theo lines, lc cột nhãn, grand = cột tổng cộng */
export type PvGeo = { top: number; c0: number; heads: number; lines: PvLine[]; lc: number; cols: number; grand: (k: number) => boolean; bandRows?: boolean; bandCols?: boolean };
export function pivotElStyle(el: Record<string, TsDxf>, g: PvGeo, r: number, c: number, theme?: string[]): Style {
  const o: Style = {};
  const on = (d: TsDxf | undefined, x: Rect) => {
    if (!d) return;
    if (d.f) o.fill = colHex(d.f, theme); if (d.c) o.color = colHex(d.c, theme);
    if (d.b) o.b = true; if (d.i) o.i = true; if (d.u) o.u = true; if (d.s) o.strike = true;
    const put = (v: [string, TsColor] | undefined, k: 'bt' | 'bb' | 'bl' | 'br') => { if (v) { o[k] = v[0] as BorderK; o[`${k}C`] = colHex(v[1], theme); } };
    const b = d.bd; if (!b) return;
    put(r === x.r0 ? b.t : b.h, 'bt'); put(r === x.r1 ? b.b : b.h, 'bb'); put(c === x.c0 ? b.l : b.v, 'bl'); put(c === x.c1 ? b.r : b.v, 'br');
  };
  const r1 = g.top + g.heads + g.lines.length - 1, c1 = g.c0 + g.cols - 1;
  if (r < g.top) { const lab = c === g.c0; on(el.wholeTable, { r0: r, r1: r, c0: g.c0, c1: g.c0 + 1 }); on(lab ? el.pageFieldLabels : el.pageFieldValues, { r0: r, r1: r, c0: c, c1: c }); return o; }
  const all: Rect = { r0: g.top, r1, c0: g.c0, c1 }, row: Rect = { ...all, r0: r, r1: r }, hdr = r < g.top + g.heads, ln = hdr ? null : g.lines[r - g.top - g.heads], k = c - g.c0 - g.lc;
  on(el.wholeTable, all);
  if (!hdr && g.bandCols && k >= 0 && ln !== 'grand') {
    const n1 = el.firstColumnStripe?.n ?? 1, n2 = el.secondColumnStripe?.n ?? 1, q = k % (n1 + n2), a = q < n1, s0 = c - (a ? q : q - n1);
    on(a ? el.firstColumnStripe : el.secondColumnStripe, { r0: g.top + g.heads, r1, c0: s0, c1: s0 + (a ? n1 : n2) - 1 });
  }
  if (!hdr && g.bandRows && (ln === 'item' || ln === 'head')) {
    const n1 = el.firstRowStripe?.n ?? 1, n2 = el.secondRowStripe?.n ?? 1, i = r - g.top - g.heads, q = i % (n1 + n2), a = q < n1, s0 = r - (a ? q : q - n1);
    on(a ? el.firstRowStripe : el.secondRowStripe, { ...all, r0: s0, r1: s0 + (a ? n1 : n2) - 1 });
  }
  if (k >= 0 && g.grand(k)) on(el.lastColumn, { ...all, c0: c, c1: c });
  if (c === g.c0 && g.lc) on(el.firstColumn, { ...all, c1: c });
  if (hdr) { on(el.headerRow, { ...all, r1: g.top + g.heads - 1 }); if (c === g.c0 && g.lc) on(el.firstHeaderCell, { ...all, r1: g.top + g.heads - 1, c1: c }); }
  if (ln === 'head') on(el.firstRowSubheading, row);
  if (ln === 'sub') on(el.firstSubtotalRow, row);
  if (ln === 'grand') on(el.totalRow, row);
  return o;
}
