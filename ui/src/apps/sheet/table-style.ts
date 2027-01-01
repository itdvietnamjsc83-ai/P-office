/* Kiểu bảng (Định dạng như bảng) theo Excel: kiểu là một lớp hiển thị tính theo vị trí ô trong bảng và các tùy chọn
   (Hàng tiêu đề, Hàng tổng, Hàng dải màu, Cột đầu, Cột cuối, Cột dải màu) – không ghi màu vào ô. Định dạng trực tiếp của ô
   và định dạng có điều kiện đè lên kiểu bảng như Excel. Dùng chung cho lưới, bản in và hình mẫu thư viện. */
import type { Rect, SheetData, TableDef, TsDef } from './model';
import { TABLE_STYLE_DATA, type TsColor, type TsDxf } from './table-styles-data';
import { elsOf } from './ts-custom';
import { themeHex } from './theme';
import { addr, shiftFormula } from '../formula';

export const DEFAULT_TABLE_STYLE = 'TableStyleMedium2';
export const TABLE_STYLE_NAMES = Object.keys(TABLE_STYLE_DATA);
export const TABLE_GROUPS: { id: 'Light' | 'Medium' | 'Dark'; label: string }[] = [{ id: 'Light', label: 'Nhạt' }, { id: 'Medium', label: 'Trung bình' }, { id: 'Dark', label: 'Đậm' }];
/** "TableStyleMedium2" → "Kiểu bảng Trung bình 2" */
export function tableStyleLabel(name: string | undefined): string {
  if (!name) return 'Không có';
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name);
  return m ? `Kiểu bảng ${TABLE_GROUPS.find((g) => g.id === m[1])!.label} ${m[2]}` : name;
}
/** kiểu của bảng ('' = không có kiểu; bỏ trống = mặc định Trung bình 2) */
export const styleOf = (t: TableDef) => (t.style === undefined ? DEFAULT_TABLE_STYLE : t.style);

/** các bảng của trang tính (tương thích dữ liệu cũ chỉ có một bảng ở tableStyle) */
export function tablesOf(sd: SheetData): TableDef[] {
  return sd.tables ?? (sd.tableStyle ? [sd.tableStyle] : []);
}
/** bảng chứa ô (r, c) */
export const tableAt = (sd: SheetData, r: number, c: number) => tablesOf(sd).find((t) => r >= t.r0 && r <= t.r1 && c >= t.c0 && c <= t.c1) ?? null;
/** bảng chứa trọn vùng x */
export const tableOver = (sd: SheetData, x: Rect) => tablesOf(sd).find((t) => x.r0 >= t.r0 && x.r1 <= t.r1 && x.c0 >= t.c0 && x.c1 <= t.c1) ?? null;

/** kết quả cho một ô: màu/chữ và viền bốn cạnh dạng CSS */
export type TsCell = { fill?: string; color?: string; b?: boolean; i?: boolean; u?: boolean; s?: boolean; bt?: string; bb?: string; bl?: string; br?: string };
const col = (c: TsColor, theme?: string[]) => (typeof c === 'string' ? c : themeHex(c[0], c[1] ?? 0, theme));
const W: Record<string, string> = { thin: '1px solid', hair: '1px solid', dotted: '1px dotted', dashed: '1px dashed', medium: '2px solid', mediumDashed: '2px dashed', thick: '3px solid', double: '3px double' };

/** Kiểu bảng tại ô (r, c); null nếu ô ngoài bảng hoặc bảng không có kiểu */
export function tableCellStyle(t: TableDef, r: number, c: number, theme?: string[], styleName?: string, defs?: TsDef[]): TsCell | null {
  if (r < t.r0 || r > t.r1 || c < t.c0 || c > t.c1) return null;
  const st = elsOf(styleName ?? styleOf(t), defs);
  if (!st) return null;
  const header = !t.noHeader, hdr = header && r === t.r0, tot = !!t.total && r === t.r1;
  const b0 = header ? t.r0 + 1 : t.r0, b1 = t.total ? t.r1 - 1 : t.r1;
  const body = r >= b0 && r <= b1;
  const out: TsCell = {};
  const apply = (d: TsDxf | undefined, reg: Rect) => {
    if (!d) return;
    if (d.f) out.fill = col(d.f, theme);
    if (d.c) out.color = col(d.c, theme);
    if (d.b) out.b = true;
    if (d.i) out.i = true;
    if (d.u) out.u = true; if (d.s) out.s = true;
    const bd = d.bd; if (!bd) return;
    const css = (k: keyof NonNullable<TsDxf['bd']>) => { const v = bd[k]; return v ? `${W[v[0]] ?? '1px solid'} ${col(v[1], theme)}` : undefined; };
    const top = r === reg.r0 ? css('t') : css('h'), bottom = r === reg.r1 ? css('b') : css('h');
    const left = c === reg.c0 ? css('l') : css('v'), right = c === reg.c1 ? css('r') : css('v');
    if (top) out.bt = top; if (bottom) out.bb = bottom; if (left) out.bl = left; if (right) out.br = right;
  };
  const whole: Rect = { r0: t.r0, r1: t.r1, c0: t.c0, c1: t.c1 };
  apply(st.wholeTable, whole);
  // thứ tự áp dụng theo ECMA-376: cả bảng → dải cột → dải hàng → cột cuối → cột đầu → hàng tiêu đề → hàng tổng → ô góc
  if (t.bandCols && body) {
    const n1 = st.firstColumnStripe?.n ?? 1, n2 = st.secondColumnStripe?.n ?? 1, k = (c - t.c0) % (n1 + n2);
    const first = k < n1, s0 = c - (first ? k : k - n1);
    apply(first ? st.firstColumnStripe : st.secondColumnStripe, { r0: b0, r1: b1, c0: s0, c1: s0 + (first ? n1 : n2) - 1 });
  }
  if (t.banded !== false && body) {
    const n1 = st.firstRowStripe?.n ?? 1, n2 = st.secondRowStripe?.n ?? 1, k = (r - b0) % (n1 + n2);
    const first = k < n1, s0 = r - (first ? k : k - n1);
    apply(first ? st.firstRowStripe : st.secondRowStripe, { r0: s0, r1: s0 + (first ? n1 : n2) - 1, c0: t.c0, c1: t.c1 });
  }
  if (t.lastCol && c === t.c1) apply(st.lastColumn, { ...whole, c0: t.c1 });
  if (t.firstCol && c === t.c0) apply(st.firstColumn, { ...whole, c1: t.c0 });
  if (hdr) apply(st.headerRow, { ...whole, r1: t.r0 });
  if (tot) apply(st.totalRow, { ...whole, r0: t.r1 });
  if (hdr && t.firstCol && c === t.c0) apply(st.firstHeaderCell, { r0: r, r1: r, c0: c, c1: c });
  if (hdr && t.lastCol && c === t.c1) apply(st.lastHeaderCell, { r0: r, r1: r, c0: c, c1: c });
  if (tot && t.firstCol && c === t.c0) apply(st.firstTotalCell, { r0: r, r1: r, c0: c, c1: c });
  if (tot && t.lastCol && c === t.c1) apply(st.lastTotalCell, { r0: r, r1: r, c0: c, c1: c });
  return Object.keys(out).length ? out : null;
}
/** Kiểu bảng tại ô của trang tính (bảng nào chứa ô đó); preview: kiểu đang rê chuột trên thư viện cho bảng ở ô hiện hành */
export function sheetTableCell(sd: SheetData, r: number, c: number, preview?: { t: TableDef; style: string } | null): TsCell | null {
  const t = tableAt(sd, r, c);
  if (!t) return null;
  return tableCellStyle(t, r, c, sd.theme, preview && preview.t.r0 === t.r0 && preview.t.c0 === t.c0 ? preview.style : undefined, sd.tstyles);
}
/** CSS nội tuyến (bản in) */
export function tsCssText(x: TsCell | null): string {
  if (!x) return '';
  const o: string[] = [];
  if (x.fill) o.push(`background:${x.fill}`); if (x.color) o.push(`color:${x.color}`); if (x.b) o.push('font-weight:700'); if (x.i) o.push('font-style:italic'); if (x.u || x.s) o.push(`text-decoration:${[x.u ? 'underline' : '', x.s ? 'line-through' : ''].filter(Boolean).join(' ')}`);
  if (x.bt) o.push(`border-top:${x.bt}`); if (x.bb) o.push(`border-bottom:${x.bb}`); if (x.bl) o.push(`border-left:${x.bl}`); if (x.br) o.push(`border-right:${x.br}`);
  return o.join(';');
}
/** tên bảng chưa dùng trong sổ: Bảng1, Bảng2… */
export function nextTableName(book: SheetData[], base = 'Bảng'): string {
  const used = new Set(book.flatMap((s) => tablesOf(s).map((t) => (t.name ?? '').toLowerCase())));
  let i = 1; while (used.has(`${base}${i}`.toLowerCase())) i++;
  return `${base}${i}`;
}

/** Tên bảng hợp lệ theo Excel: bắt đầu bằng chữ cái, "_" hoặc "\"; chỉ chữ, số, "." và "_"; không trùng tham chiếu ô
    (A1, R1C1), không trùng tên bảng/tên đã định nghĩa khác trong sổ (không phân biệt hoa thường). Trả về lời báo lỗi hoặc ''. */
export function tableNameError(name: string, used: string[]): string {
  const n = name.trim();
  if (!n) return 'Tên bảng không được để trống.';
  if (n.length > 255) return 'Tên bảng dài quá 255 ký tự.';
  if (!/^[\p{L}_\\][\p{L}\p{N}._]*$/u.test(n)) return 'Tên bảng phải bắt đầu bằng chữ cái hoặc dấu gạch dưới, không có dấu cách hay ký tự đặc biệt.';
  if (/^[A-Za-z]{1,3}\d+$/.test(n) || /^[RrCc]\d*([RrCc]\d*)?$/.test(n)) return 'Tên bảng không được trùng với tham chiếu ô (vd. A1, R1C1).';
  if (used.some((u) => u.toLowerCase() === n.toLowerCase())) return `Tên “${n}” đã được dùng trong sổ tính.`;
  return '';
}

/** bảng đang giữ bộ lọc của trang tính (nút lọc ở hàng tiêu đề bảng) */
export const ownsFilter = (t: TableDef, f: Rect | undefined) => !!f && !t.noHeader && f.r0 === t.r0 && f.c0 === t.c0 && f.c1 === t.c1;
/** vùng lọc của bảng: hàng tiêu đề tới hàng dữ liệu cuối (không gồm hàng tổng) */
export const filterRectOf = (t: TableDef): Rect => ({ r0: t.r0, c0: t.c0, r1: t.total ? t.r1 - 1 : t.r1, c1: t.c1 });

/** Hàm của hàng tổng (Excel: None, Average, Count, Count Numbers, Max, Min, Sum, StdDev, Var) → mã SUBTOTAL */
export const TOTAL_FNS: { label: string; code: number | null }[] = [
  { label: 'Không có', code: null }, { label: 'Trung bình', code: 101 }, { label: 'Đếm', code: 103 }, { label: 'Đếm số', code: 102 },
  { label: 'Lớn nhất', code: 104 }, { label: 'Nhỏ nhất', code: 105 }, { label: 'Tổng', code: 109 }, { label: 'Độ lệch chuẩn', code: 107 }, { label: 'Phương sai', code: 110 },
];
/** mã SUBTOTAL đang dùng ở ô hàng tổng (null nếu không phải công thức SUBTOTAL) */
export const totalCodeOf = (v: string | undefined) => { const m = /^=SUBTOTAL\((\d+),/i.exec(v ?? ''); return m ? +m[1] : null; };

/** Kiểu bảng tại ô → định dạng trực tiếp (khi Chuyển thành vùng dữ liệu: Excel giữ nguyên dáng bảng bằng định dạng ô).
    Chỉ điền phần ô chưa tự định dạng (nền, màu chữ, đậm/nghiêng, viền kèm màu). */
export function bakeTableStyle(sd: SheetData, t: TableDef) {
  for (let r = t.r0; r <= t.r1; r++) for (let c = t.c0; c <= t.c1; c++) {
    const x = tableCellStyle(t, r, c, sd.theme, undefined, sd.tstyles); if (!x) continue;
    const a = addr(r, c), cell = sd.cells[a] ?? { v: '' }, s = { ...(cell.s ?? {}) };
    if (x.fill && !s.fill) s.fill = x.fill;
    if (x.color && !s.color) s.color = x.color;
    if (x.b && s.b === undefined) s.b = true;
    if (x.i && s.i === undefined) s.i = true;
    // viền của kiểu bảng (chuỗi CSS "2px solid #4472C4") → viền ô kèm màu
    for (const [css, k, kc] of [[x.bt, 'bt', 'btC'], [x.bb, 'bb', 'bbC'], [x.bl, 'bl', 'blC'], [x.br, 'br', 'brC']] as const) {
      if (!css || s[k]) continue;
      const m = /^(\d+)px\s+(\w+)\s*(#[0-9a-fA-F]{6})?/.exec(css); if (!m) continue;
      s[k] = m[2] === 'double' ? 'double' : m[2] === 'dotted' ? 'dotted' : m[2] === 'dashed' ? (+m[1] > 1 ? 'mediumDashed' : 'dashed') : +m[1] >= 3 ? 'thick' : +m[1] === 2 ? 'medium' : 'thin';
      if (m[3] && m[3].toUpperCase() !== '#000000') s[kc] = m[3].toUpperCase();
    }
    cell.s = s; sd.cells[a] = cell;
  }
}

/** Hàng mới của bảng (gõ ngay dưới bảng): cột tính toán – mọi hàng dữ liệu cùng một công thức, chỉ khác số hàng – tự có
    công thức như Excel (bảng 5.000 hàng: so hàng đầu, hàng cuối và tối đa 64 hàng rải đều thay vì từng hàng). */
function fillCalcRow(sd: SheetData, t: TableDef, r: number, typedCol: number) {
  const d0 = t.noHeader ? t.r0 : t.r0 + 1, d1 = t.r1;
  if (d1 < d0) return;
  const step = Math.max(1, Math.floor((d1 - d0) / 64));
  for (let c = t.c0; c <= t.c1; c++) {
    if (c === typedCol || sd.cells[addr(r, c)]?.v) continue;
    const f0 = sd.cells[addr(d0, c)]?.v ?? '';
    if (!f0.startsWith('=')) continue;
    let ok = true;
    for (let k = d0 + step; ok && k <= d1; k = k + step > d1 && k < d1 ? d1 : k + step) ok = (sd.cells[addr(k, c)]?.v ?? '') === shiftFormula(f0, k - d0, 0);
    if (!ok) continue;
    const a = addr(r, c), above = sd.cells[addr(d1, c)];
    sd.cells[a] = { ...(above?.s ? { s: above.s } : {}), ...(sd.cells[a] ?? {}), v: shiftFormula(f0, r - d0, 0) };
  }
}

/** Tự mở rộng bảng khi gõ ngay dưới hàng cuối hoặc ngay bên phải cột cuối (Excel: AutoExpansion). Trả về true nếu bảng đổi. */
export function autoExpand(sd: SheetData, r: number, c: number): boolean {
  const list = tablesOf(sd);
  if (!list.length || tableAt(sd, r, c)) return false;
  for (const t of list) {
    const below = !t.total && r === t.r1 + 1 && c >= t.c0 && c <= t.c1;
    const right = c === t.c1 + 1 && r >= t.r0 && r <= t.r1;
    if (!below && !right) continue;
    const grown: TableDef = below ? { ...t, r1: t.r1 + 1 } : { ...t, c1: t.c1 + 1 };
    if (list.some((o) => o !== t && !(grown.r1 < o.r0 || grown.r0 > o.r1 || grown.c1 < o.c0 || grown.c0 > o.c1))) return false;
    const f = sd.filter, owned = ownsFilter(t, f);
    if (right && !t.noHeader && r !== t.r0) {
      // cột mới cần tên tiêu đề: Cột1, Cột2… chưa dùng trong bảng
      const used = new Set(Array.from({ length: t.c1 - t.c0 + 1 }, (_, k) => (sd.cells[addr(t.r0, t.c0 + k)]?.v ?? '').toLowerCase()));
      let k = 1; while (used.has(`cột${k}`)) k++;
      const a = addr(t.r0, c); sd.cells[a] = { ...(sd.cells[a] ?? {}), v: `Cột${k}` };
    }
    if (right && t.hdr) grown.hdr = [...t.hdr, ''];
    if (below) fillCalcRow(sd, t, r, c);
    sd.tables = list.map((o) => (o === t ? grown : o));
    delete sd.tableStyle;
    if (owned && f) sd.filter = { ...f, ...filterRectOf(grown) };
    return true;
  }
  return false;
}
