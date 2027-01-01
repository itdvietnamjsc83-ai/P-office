/* Kiểu ô như Excel (S21 góp ý sau 1.0.2): kiểu dựng sẵn (Tốt/Xấu/Trung tính, Dữ liệu và mô hình, Tiêu đề và đề mục,
   kiểu theo màu chủ đề 20%/40%/60%/Nhấn, định dạng số) và kiểu tùy chỉnh (Kiểu ô mới…).
   Mỗi kiểu chỉ gồm một số nhóm định dạng (Số, Căn chỉnh, Phông, Viền, Tô màu, Bảo vệ) – áp kiểu thì các nhóm đó của ô
   được thay bằng của kiểu, nhóm khác giữ nguyên (như hộp "Kiểu bao gồm" của Excel). Tên ghi vào XLSX là tên tiếng Anh
   kèm builtinId để Excel hiện đúng tên theo ngôn ngữ của Excel. */
import type { NamedStyle, SheetData, Style, StyleCat } from './model';
import { DEFAULT_THEME, themeHex } from './theme';
import { borderCss, cellBgImage } from './style-css';

export type { NamedStyle, StyleCat };
export const STYLE_CATS: { k: StyleCat; label: string }[] = [
  { k: 'num', label: 'Số' }, { k: 'align', label: 'Căn chỉnh' }, { k: 'font', label: 'Phông' },
  { k: 'border', label: 'Viền' }, { k: 'fill', label: 'Tô màu' }, { k: 'prot', label: 'Bảo vệ' },
];
export const CAT_KEYS: Record<StyleCat, (keyof Style)[]> = {
  num: ['fmt'], align: ['align', 'valign', 'wrap', 'shrink', 'indent', 'rot', 'dir'], font: ['b', 'i', 'u', 'ul', 'strike', 'va', 'font', 'size', 'color'],
  border: ['bt', 'bb', 'bl', 'br', 'btC', 'bbC', 'blC', 'brC', 'dgU', 'dgD', 'dgC'], fill: ['fill', 'pat', 'patC', 'grad'], prot: ['unlocked', 'fhide'],
};
const ALL: StyleCat[] = ['num', 'align', 'font', 'border', 'fill', 'prot'];

/** nhãn tiếng Việt của kiểu dựng sẵn (tên trong tệp giữ tiếng Anh như Excel) */
const VI: Record<string, string> = {
  Normal: 'Bình thường', Bad: 'Xấu', Good: 'Tốt', Neutral: 'Trung tính',
  Calculation: 'Tính toán', 'Check Cell': 'Ô kiểm tra', 'Explanatory Text': 'Chú giải', Input: 'Nhập liệu', 'Linked Cell': 'Ô liên kết', Note: 'Ghi chú', Output: 'Kết quả', 'Warning Text': 'Cảnh báo',
  'Heading 1': 'Đề mục 1', 'Heading 2': 'Đề mục 2', 'Heading 3': 'Đề mục 3', 'Heading 4': 'Đề mục 4', Title: 'Tiêu đề', Total: 'Tổng',
  Comma: 'Phân cách nghìn', 'Comma [0]': 'Phân cách nghìn [0]', Currency: 'Tiền tệ', 'Currency [0]': 'Tiền tệ [0]', Percent: 'Phần trăm',
};
export const styleLabel = (name: string) => VI[name] ?? (/^(20|40|60)% - Accent(\d)$/.exec(name) ? name.replace(/Accent(\d)/, 'Nhấn $1') : /^Accent(\d)$/.test(name) ? name.replace('Accent', 'Nhấn ') : name);

const box = (k: Style['bt'], c: string): Style => ({ bt: k, bb: k, bl: k, br: k, btC: c, bbC: c, blC: c, brC: c });
/** các nhóm kiểu dựng sẵn theo thứ tự của thư viện Kiểu ô trong Excel */
export function builtinGroups(theme?: string[]): { title: string; items: NamedStyle[] }[] {
  const th = theme?.length ? theme : DEFAULT_THEME;
  const dk2 = themeHex(3, 0, th), acc = (n: number, tint = 0) => themeHex(3 + n, tint, th);
  const ns = (name: string, builtin: number, inc: StyleCat[], s: Style): NamedStyle => ({ name, builtin, inc, s });
  const themed: NamedStyle[] = [];
  for (const [pct, tint, white] of [[20, 0.7999, false], [40, 0.5999, false], [60, 0.3999, true]] as const)
    for (let n = 1; n <= 6; n++) themed.push(ns(`${pct}% - Accent${n}`, 25 + 4 * n + pct / 20, ['font', 'fill'], { fill: acc(n, tint), ...(white ? { color: '#FFFFFF' } : {}) }));
  for (let n = 1; n <= 6; n++) themed.push(ns(`Accent${n}`, 25 + 4 * n, ['font', 'fill'], { fill: acc(n), color: '#FFFFFF' }));
  return [
    { title: 'Tốt, xấu và trung tính', items: [
      ns('Normal', 0, ALL, {}),
      ns('Bad', 27, ['font', 'fill'], { color: '#9C0006', fill: '#FFC7CE' }),
      ns('Good', 26, ['font', 'fill'], { color: '#006100', fill: '#C6EFCE' }),
      ns('Neutral', 28, ['font', 'fill'], { color: '#9C5700', fill: '#FFEB9C' }),
    ] },
    { title: 'Dữ liệu và mô hình', items: [
      ns('Calculation', 22, ['font', 'border', 'fill'], { b: true, color: '#FA7D00', fill: '#F2F2F2', ...box('thin', '#7F7F7F') }),
      ns('Check Cell', 23, ['font', 'border', 'fill'], { b: true, color: '#FFFFFF', fill: '#A5A5A5', ...box('double', '#3F3F3F') }),
      ns('Explanatory Text', 53, ['font'], { i: true, color: '#7F7F7F' }),
      ns('Input', 20, ['font', 'border', 'fill'], { color: '#3F3F76', fill: '#FFCC99', ...box('thin', '#7F7F7F') }),
      ns('Linked Cell', 24, ['font', 'border'], { color: '#FA7D00', bb: 'double', bbC: '#FF8001' }),
      ns('Note', 10, ['border', 'fill'], { fill: '#FFFFCC', ...box('thin', '#B2B2B2') }),
      ns('Output', 21, ['font', 'border', 'fill'], { b: true, color: '#3F3F3F', fill: '#F2F2F2', ...box('thin', '#3F3F3F') }),
      ns('Warning Text', 11, ['font'], { color: '#FF0000' }),
    ] },
    { title: 'Tiêu đề và đề mục', items: [
      ns('Heading 1', 16, ['font', 'border'], { b: true, size: 15, color: dk2, bb: 'thick', bbC: acc(1) }),
      ns('Heading 2', 17, ['font', 'border'], { b: true, size: 13, color: dk2, bb: 'thick', bbC: acc(1, 0.4999) }),
      ns('Heading 3', 18, ['font', 'border'], { b: true, size: 11, color: dk2, bb: 'medium', bbC: acc(1, 0.3999) }),
      ns('Heading 4', 19, ['font'], { b: true, size: 11, color: dk2 }),
      ns('Title', 15, ['font'], { size: 18, color: dk2 }),
      ns('Total', 25, ['font', 'border'], { b: true, bt: 'thin', btC: acc(1), bb: 'double', bbC: acc(1) }),
    ] },
    { title: 'Kiểu ô theo màu chủ đề', items: themed },
    { title: 'Định dạng số', items: [
      ns('Comma', 3, ['num'], { fmt: 'number2' }), ns('Comma [0]', 6, ['num'], { fmt: 'number0' }),
      ns('Currency', 4, ['num'], { fmt: 'currency2' }), ns('Currency [0]', 7, ['num'], { fmt: 'currency0' }),
      ns('Percent', 5, ['num'], { fmt: 'percent0' }),
    ] },
  ];
}
export const builtinStyles = (theme?: string[]) => builtinGroups(theme).flatMap((g) => g.items);
/** kiểu tùy chỉnh của sổ (lưu chung ở mọi trang tính để xóa/di chuyển trang không mất) */
export const customStyles = (book: SheetData[]) => book.find((s) => s.cellStyles?.length)?.cellStyles ?? [];
/** tìm kiểu theo tên (tùy chỉnh trước, rồi dựng sẵn) */
export function findStyle(book: SheetData[], name: string, theme?: string[]): NamedStyle | undefined {
  const k = name.toLowerCase();
  return customStyles(book).find((x) => x.name.toLowerCase() === k) ?? builtinStyles(theme).find((x) => x.name.toLowerCase() === k);
}

/** hai kiểu cùng định nghĩa (không kể thứ tự ghi) */
export const sameNs = (a: NamedStyle, b: NamedStyle) => { const sig = (x: NamedStyle) => JSON.stringify([[...x.inc].sort(), Object.entries(x.s).filter(([, v]) => v !== undefined && v !== false).sort(([p], [q]) => (p < q ? -1 : 1))]); return sig(a) === sig(b); };
/** áp kiểu lên định dạng hiện có của ô: các nhóm thuộc kiểu được thay hẳn, nhóm khác giữ nguyên (như Excel) */
export function applyNamedStyle(cur: Style | undefined, ns: NamedStyle): Style {
  const out: Style = { ...(cur ?? {}) };
  for (const cat of ns.inc) for (const k of CAT_KEYS[cat]) delete out[k];
  for (const cat of ns.inc) for (const k of CAT_KEYS[cat]) if (ns.s[k] !== undefined) (out as Record<string, unknown>)[k] = ns.s[k];
  if (ns.name === 'Normal') delete out.cs; else out.cs = ns.name;
  return out;
}
/** kiểu mới "theo mẫu" từ định dạng của ô hiện hành (Kiểu ô mới… của Excel) */
export function styleFromCell(name: string, s: Style | undefined, inc: StyleCat[]): NamedStyle {
  const pick: Style = {};
  for (const cat of inc) for (const k of CAT_KEYS[cat]) if (s?.[k] !== undefined) (pick as Record<string, unknown>)[k] = s[k];
  return { name, inc, s: pick };
}
/** CSS cho ô mẫu trong thư viện (chữ là tên kiểu, đúng định dạng của kiểu) */
export function styleTileCss(s: Style): Record<string, string | number> {
  const bd = borderCss;
  const o: Record<string, string | number> = {};
  if (s.fill) o.background = s.fill;
  const img = cellBgImage(s); if (img) o.backgroundImage = img;
  if (s.color) o.color = s.color;
  if (s.b) o.fontWeight = 700;
  if (s.i) o.fontStyle = 'italic';
  if (s.size) o.fontSize = `${Math.min(15, Math.max(9, s.size * 0.8))}pt`;
  for (const [side, k, c] of [['Top', s.bt, s.btC], ['Bottom', s.bb, s.bbC], ['Left', s.bl, s.blC], ['Right', s.br, s.brC]] as const) { const v = bd(k, c); if (v) o['border' + side] = v; }
  return o;
}
/** tên kiểu tùy chỉnh hợp lệ: không trống, không trùng kiểu đã có (kể cả dựng sẵn) */
export function styleNameError(name: string, book: SheetData[], theme?: string[], except?: string): string | null {
  const n = name.trim();
  if (!n) return 'Hãy nhập tên kiểu.';
  if (n.length > 255) return 'Tên kiểu quá dài.';
  const k = n.toLowerCase();
  if (k !== except?.toLowerCase() && (builtinStyles(theme).some((x) => x.name.toLowerCase() === k || styleLabel(x.name).toLowerCase() === k) || customStyles(book).some((x) => x.name.toLowerCase() === k))) return 'Đã có kiểu tên này.';
  return null;
}
