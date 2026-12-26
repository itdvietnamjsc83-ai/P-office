/* =====================================================================
   Thẻ Số của hộp thoại Định dạng ô: 12 nhóm như Excel (Chung, Số, Tiền tệ, Kế toán, Ngày, Giờ,
   Phần trăm, Phân số, Khoa học, Văn bản, Đặc biệt, Tùy chỉnh), sinh mã định dạng từ lựa chọn
   và nhận dạng ngược mã của ô để mở đúng nhóm/tùy chọn.
   ===================================================================== */

export type NumCat = 'general' | 'number' | 'currency' | 'accounting' | 'date' | 'time' | 'percent' | 'fraction' | 'scientific' | 'text' | 'special' | 'custom';
export const NUM_CATS: [NumCat, string][] = [
  ['general', 'Chung'], ['number', 'Số'], ['currency', 'Tiền tệ'], ['accounting', 'Kế toán'], ['date', 'Ngày'], ['time', 'Giờ'],
  ['percent', 'Phần trăm'], ['fraction', 'Phân số'], ['scientific', 'Khoa học'], ['text', 'Văn bản'], ['special', 'Đặc biệt'], ['custom', 'Tùy chỉnh'],
];
export const NUM_DESC: Record<NumCat, string> = {
  general: 'Ô định dạng Chung không có định dạng số cụ thể.',
  number: 'Số dùng để hiển thị số nói chung. Tiền tệ và Kế toán có định dạng chuyên biệt cho giá trị tiền.',
  currency: 'Định dạng Tiền tệ dùng cho giá trị tiền nói chung. Dùng định dạng Kế toán để căn thẳng dấu thập phân trong một cột.',
  accounting: 'Định dạng Kế toán căn thẳng ký hiệu tiền tệ và dấu thập phân trong một cột.',
  date: 'Định dạng Ngày hiển thị số sê-ri ngày giờ thành giá trị ngày. Định dạng có dấu sao (*) theo thiết đặt ngày của hệ điều hành.',
  time: 'Định dạng Giờ hiển thị số sê-ri ngày giờ thành giá trị giờ. Định dạng có dấu sao (*) theo thiết đặt giờ của hệ điều hành.',
  percent: 'Định dạng Phần trăm nhân giá trị ô với 100 và hiển thị kết quả kèm ký hiệu phần trăm.',
  fraction: 'Định dạng Phân số hiển thị phần lẻ của số dưới dạng phân số.',
  scientific: 'Định dạng Khoa học hiển thị số dưới dạng lũy thừa của 10 (E+).',
  text: 'Ô định dạng Văn bản được coi là văn bản ngay cả khi có số. Ô hiển thị đúng như nội dung đã nhập.',
  special: 'Định dạng Đặc biệt dùng cho mã bưu chính, số điện thoại, số căn cước, mã số thuế.',
  custom: 'Nhập mã định dạng số, dùng một trong các mã có sẵn làm điểm bắt đầu.',
};
/** ký hiệu tiền tệ: [nhãn, trước số, sau số] */
export const SYMBOLS: [string, string, string][] = [
  ['Không có', '', ''], ['₫ Tiếng Việt', '', ' "₫"'], ['$ Tiếng Anh (Mỹ)', '"$"', ''], ['€ Euro', '', ' "€"'], ['£ Tiếng Anh (Anh)', '"£"', ''],
  ['¥ Tiếng Nhật', '"¥"', ''], ['¥ Tiếng Trung (Trung Quốc)', '[$¥-804]', ''], ['₩ Tiếng Hàn', '"₩"', ''], ['฿ Tiếng Thái', '"฿"', ''], ['VND', '', ' "VND"'], ['USD', '[$USD] ', ''],
];
/** mẫu số âm: nhãn mẫu và màu */
export const NEG_STYLES: { label: (s: string) => string; red: boolean }[] = [
  { label: (s) => '-' + s, red: false }, { label: (s) => s, red: true }, { label: (s) => `(${s})`, red: false }, { label: (s) => `(${s})`, red: true },
];
const zeros = (n: number) => (n > 0 ? '.' + '0'.repeat(n) : '');
const negWrap = (p: string, neg: number) => (neg === 1 ? `${p};[Red]${p}` : neg === 2 ? `${p}_);(${p})` : neg === 3 ? `${p}_);[Red](${p})` : p);
export const numberCode = (dec: number, sep: boolean, neg: number) => negWrap((sep ? '#,##0' : '0') + zeros(dec), neg);
export const currencyCode = (dec: number, sym: number, neg: number) => { const [, pre, suf] = SYMBOLS[sym] ?? SYMBOLS[0]; return negWrap(`${pre}#,##0${zeros(dec)}${suf}`, neg); };
export function accountingCode(dec: number, sym: number): string {
  const [, pre, suf] = SYMBOLS[sym] ?? SYMBOLS[0];
  const n = `#,##0${zeros(dec)}`, z = `"-"${dec ? '?'.repeat(dec) : ''}`;
  return `_-${pre}* ${n}${suf}_-;-${pre}* ${n}${suf}_-;_-${pre}* ${z}${suf}_-;_-@_-`;
}
export const percentCode = (dec: number) => `0${zeros(dec)}%`;
export const scientificCode = (dec: number) => `0${zeros(dec)}E+00`;

export const DATE_TYPES: [string, string][] = [
  ['dd/mm/yyyy', '*Ngày dạng ngắn'], ['dddd, dd mmmm, yyyy', '*Ngày dạng dài'], ['d/m/yyyy', ''], ['d/m/yy', ''], ['dd/mm/yy', ''], ['dd-mm-yyyy', ''], ['yyyy-mm-dd', ''],
  ['d-mmm', ''], ['d-mmm-yy', ''], ['dd-mmm-yy', ''], ['mmm-yy', ''], ['mmmm yyyy', ''], ['"Ngày" dd "tháng" mm "năm" yyyy', ''], ['dddd', ''], ['dd/mm/yyyy h:mm', ''], ['dd/mm/yyyy hh:mm:ss', ''],
];
export const TIME_TYPES: [string, string][] = [
  ['h:mm:ss', '*Giờ của hệ thống'], ['h:mm', ''], ['hh:mm', ''], ['hh:mm:ss', ''], ['h:mm AM/PM', ''], ['h:mm:ss AM/PM', ''], ['mm:ss', ''], ['mm:ss.0', ''], ['[h]:mm:ss', ''], ['dd/mm/yyyy h:mm', ''],
];
export const FRACTION_TYPES: [string, string][] = [
  ['# ?/?', 'Tối đa một chữ số (1/4)'], ['# ??/??', 'Tối đa hai chữ số (21/25)'], ['# ???/???', 'Tối đa ba chữ số (312/943)'],
  ['# ?/2', 'Theo nửa (1/2)'], ['# ?/4', 'Theo phần tư (2/4)'], ['# ?/8', 'Theo phần tám (4/8)'], ['# ??/16', 'Theo phần mười sáu (8/16)'], ['# ?/10', 'Theo phần mười (3/10)'], ['# ??/100', 'Theo phần trăm (30/100)'],
];
export const SPECIAL_TYPES: [string, string][] = [
  ['000000', 'Mã bưu chính (6 số)'], ['0### ### ###', 'Số điện thoại di động'], ['(0##) #### ####', 'Số điện thoại cố định'], ['000000000000', 'Số căn cước (12 số)'], ['0000000000', 'Mã số thuế (10 số)'], ['0000000000-000', 'Mã số thuế đơn vị phụ thuộc (13 số)'],
];
/** danh sách mã có sẵn ở nhóm Tùy chỉnh (như Excel) */
export const CUSTOM_BUILTIN: string[] = [
  'General', '0', '0.00', '#,##0', '#,##0.00', '#,##0_);(#,##0)', '#,##0_);[Red](#,##0)', '#,##0.00_);(#,##0.00)', '#,##0.00_);[Red](#,##0.00)',
  '#,##0 "₫"', '#,##0 "₫";[Red]-#,##0 "₫"', '"$"#,##0_);("$"#,##0)', '"$"#,##0.00_);[Red]("$"#,##0.00)', '0%', '0.00%', '0.00E+00', '##0.0E+0', '# ?/?', '# ??/??',
  'dd/mm/yyyy', 'd-mmm-yy', 'd-mmm', 'mmm-yy', 'h:mm AM/PM', 'h:mm:ss AM/PM', 'h:mm', 'h:mm:ss', 'dd/mm/yyyy h:mm', 'mm:ss', 'mm:ss.0', '@', '[h]:mm:ss',
  '_-* #,##0 "₫"_-;-* #,##0 "₫"_-;_-* "-" "₫"_-;_-@_-', '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-', '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-',
  '#,##0,," tr"', '"Ngày" dd "tháng" mm "năm" yyyy', '#,##0;(#,##0);"-"',
];

export interface NumState { cat: NumCat; dec: number; sep: boolean; neg: number; sym: number; type: string; code: string }
export const DEFAULT_NUM: Omit<NumState, 'cat' | 'code'> = { dec: 2, sep: false, neg: 0, sym: 1, type: '' };
let MAP: Map<string, Partial<NumState>> | null = null;
function table(): Map<string, Partial<NumState>> {
  if (MAP) return MAP;
  const m = new Map<string, Partial<NumState>>();
  const put = (code: string, st: Partial<NumState>) => { if (!m.has(code)) m.set(code, st); };
  put('General', { cat: 'general' }); put('@', { cat: 'text' });
  for (let dec = 0; dec <= 10; dec++) {
    for (const sep of [false, true]) for (let neg = 0; neg < 4; neg++) put(numberCode(dec, sep, neg), { cat: 'number', dec, sep, neg });
    for (let sym = 0; sym < SYMBOLS.length; sym++) { for (let neg = 0; neg < 4; neg++) put(currencyCode(dec, sym, neg), { cat: 'currency', dec, sym, neg }); put(accountingCode(dec, sym), { cat: 'accounting', dec, sym }); }
    put(percentCode(dec), { cat: 'percent', dec }); put(scientificCode(dec), { cat: 'scientific', dec });
  }
  for (const [c] of DATE_TYPES) put(c, { cat: 'date', type: c });
  for (const [c] of TIME_TYPES) put(c, { cat: 'time', type: c });
  for (const [c] of FRACTION_TYPES) put(c, { cat: 'fraction', type: c });
  for (const [c] of SPECIAL_TYPES) put(c, { cat: 'special', type: c });
  MAP = m;
  return m;
}
/** nhận dạng mã → nhóm và tùy chọn (không khớp mẫu nào → Tùy chỉnh) */
export function detectNum(code: string): NumState {
  const hit = table().get(code || 'General');
  return { ...DEFAULT_NUM, cat: 'custom', type: code, ...hit, code: code || 'General' } as NumState;
}
/** mã định dạng của trạng thái thẻ Số */
export function codeOf(st: NumState): string {
  switch (st.cat) {
    case 'general': return 'General';
    case 'number': return numberCode(st.dec, st.sep, st.neg);
    case 'currency': return currencyCode(st.dec, st.sym, st.neg);
    case 'accounting': return accountingCode(st.dec, st.sym);
    case 'percent': return percentCode(st.dec);
    case 'scientific': return scientificCode(st.dec);
    case 'text': return '@';
    case 'date': return st.type || DATE_TYPES[0][0];
    case 'time': return st.type || TIME_TYPES[0][0];
    case 'fraction': return st.type || FRACTION_TYPES[0][0];
    case 'special': return st.type || SPECIAL_TYPES[0][0];
    default: return st.code || 'General';
  }
}
/** nhóm của mã (cho ô Định dạng số trên Ribbon) */
export const catOf = (code: string): NumCat => detectNum(code).cat;
