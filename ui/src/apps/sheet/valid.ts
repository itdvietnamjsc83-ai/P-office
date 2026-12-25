/* Xác thực dữ liệu như Excel: kiểm giá trị gõ vào theo kiểu (số nguyên, thập phân, danh sách, ngày, giờ, độ dài, công thức),
   danh sách lấy từ vùng ô/tên vùng luôn theo số liệu hiện hành, chép/dán mang quy tắc theo ô.
   f1/f2 lưu như trong XLSX: không có dấu =, viết cho ô trên trái của vùng (tham chiếu tương đối dời theo từng ô). */
import { addr, evaluate, fromSerial, getValue, parseDate, shiftFormula, type Book } from '../formula';
import { formatDateCode } from '../numfmt';
import { parseEntry } from './entry';
import type { Rect, SheetData, Valid } from './model';

export type VType = NonNullable<Valid['type']>;
export const V_TYPES: [VType, string][] = [['none', 'Bất kỳ giá trị nào'], ['whole', 'Số nguyên'], ['decimal', 'Số thập phân'], ['list', 'Danh sách'], ['date', 'Ngày'], ['time', 'Giờ'], ['textLength', 'Độ dài văn bản'], ['custom', 'Công thức tùy chỉnh']];
export const V_OPS: [string, string][] = [['between', 'nằm giữa'], ['notBetween', 'không nằm giữa'], ['equal', 'bằng'], ['notEqual', 'khác'], ['greaterThan', 'lớn hơn'], ['lessThan', 'nhỏ hơn'], ['greaterThanOrEqual', 'lớn hơn hoặc bằng'], ['lessThanOrEqual', 'nhỏ hơn hoặc bằng']];

const at = (f: string, v: Rect, r: number, c: number) => shiftFormula('=' + f, r - v.r0, c - v.c0).slice(1);
const quoted = (f?: string) => /^\s*"((?:[^"]|"")*)"\s*$/.exec(f ?? '');

/** Các mục của danh sách tại một ô (nguồn là vùng ô, tên vùng hoặc công thức thì đọc giá trị hiện hành) */
export function validItems(v: Valid, book: Book, si: number, r: number, c: number): string[] {
  if ((v.type ?? 'list') !== 'list') return [];
  if (!v.f1 || quoted(v.f1)) return v.list;
  try {
    const f = at(v.f1, v, r, c), here = addr(r, c);
    const ev = (x: string) => evaluate(x, book, si, new Set(), here);
    const R = Math.min(5000, Number(ev(`ROWS(${f})`))), C = Math.min(200, Number(ev(`COLUMNS(${f})`)));
    const out: string[] = [];
    for (let i = 1; i <= R; i++) for (let j = 1; j <= C; j++) {
      let x; try { x = ev(`IF(ISBLANK(INDEX(${f},${i},${j})),"",INDEX(${f},${i},${j}))`); } catch { continue; }
      const t = typeof x === 'number' ? String(x).replace('.', ',') : typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : x;
      if (t !== '') out.push(t);
    }
    return out;
  } catch { return v.list; }
}

/** Giá trị chuẩn bị ghi vào ô (r, c) có hợp lệ không; text = chữ gõ hoặc công thức */
export function validAccepts(v: Valid, book: Book, si: number, r: number, c: number, text: string, fmt?: string): boolean {
  const type = v.type ?? 'list'; if (type === 'none' || text === '') return true;
  const here = addr(r, c), nv = parseEntry(text, fmt).v;
  // sổ tạm trong đó ô đang nhập đã mang giá trị mới (công thức tùy chỉnh thường tham chiếu chính ô đó)
  const tmp: Book = { ...book, raw: (s, a) => (s === si && a === here ? nv : book.raw(s, a)), cached: undefined };
  let val: unknown; try { val = getValue(tmp, si, here); } catch { val = null; }
  if (type === 'custom') { try { const x = evaluate(at(v.f1 ?? '', v, r, c), tmp, si, new Set(), here); return typeof x === 'boolean' ? x : typeof x === 'number' ? x !== 0 : false; } catch { return false; } }
  if (type === 'list') {
    const s = val === null ? '' : typeof val === 'number' ? String(val).replace('.', ',') : typeof val === 'boolean' ? (val ? 'TRUE' : 'FALSE') : String(val);
    const same = (x: string) => x.toLowerCase() === s.toLowerCase() || x.toLowerCase() === text.toLowerCase() || (typeof val === 'number' && parseEntry(x).v === String(val));
    return validItems(v, book, si, r, c).some(same);
  }
  const num = (x: unknown): number | null => (typeof x === 'number' ? x : typeof x === 'string' ? parseDate(x) ?? null : null);
  const n = type === 'textLength' ? (val === null ? null : typeof val === 'number' ? String(val).length : String(val).length) : num(val);
  if (n === null || (type === 'whole' && !Number.isInteger(n))) return false;
  if (type === 'time' && (n < 0 || n >= 1)) return false;
  const lim = (f?: string) => { if (!f) return null; try { return num(evaluate(at(f, v, r, c), book, si, new Set(), here)); } catch { return null; } };
  const a = lim(v.f1), b = lim(v.f2), op = v.op ?? 'between';
  if (a === null || ((op === 'between' || op === 'notBetween') && b === null)) return true; // giới hạn trỏ tới ô trống/lỗi: Excel không chặn
  switch (op) {
    case 'notBetween': return n < a || n > b!;
    case 'equal': return n === a;
    case 'notEqual': return n !== a;
    case 'greaterThan': return n > a;
    case 'lessThan': return n < a;
    case 'greaterThanOrEqual': return n >= a;
    case 'lessThanOrEqual': return n <= a;
    default: return n >= a && n <= b!;
  }
}

/** chữ trong hộp thoại ↔ công thức lưu */
export function limitText(f: string | undefined, type: VType): string {
  if (!f) return '';
  if (/^-?\d+(\.\d+)?$/.test(f)) {
    const n = Number(f);
    if (type === 'date') { const d = fromSerial(n); return `${d.getUTCDate()}/${d.getUTCMonth() + 1}/${d.getUTCFullYear()}`; }
    if (type === 'time') return formatDateCode(n, 'h:mm:ss').replace(/^(\d+:\d+):00$/, '$1');
    return f.replace('.', ',');
  }
  return '=' + f;
}
export function limitValue(t: string, type: VType): string | null {
  const s = t.trim(); if (!s) return null;
  if (s.startsWith('=')) return s.length > 1 ? s.slice(1) : null;
  const v = parseEntry(s).v, d = type === 'date' ? parseDate(v) : null;
  if (d !== null) return String(d);
  return v !== '' && isFinite(Number(v)) ? v : null;
}

/* ---------- vùng áp dụng ---------- */
const hit = (a: Rect, b: Rect) => a.r0 <= b.r1 && a.r1 >= b.r0 && a.c0 <= b.c1 && a.c1 >= b.c0;
const part = (v: Valid, x: Rect): Valid => ({ ...v, r0: x.r0, c0: x.c0, r1: x.r1, c1: x.c1, ...(v.f1 && !quoted(v.f1) ? { f1: at(v.f1, v, x.r0, x.c0) } : {}), ...(v.f2 ? { f2: at(v.f2, v, x.r0, x.c0) } : {}) });
/** bỏ quy tắc trong vùng x; quy tắc phủ rộng hơn thì giữ phần còn lại */
export function validClear(list: Valid[] | undefined, x: Rect): Valid[] {
  return (list ?? []).flatMap((v) => {
    if (!hit(v, x)) return [v];
    const out: Valid[] = [], t = Math.max(v.r0, x.r0), b = Math.min(v.r1, x.r1);
    if (v.r0 < x.r0) out.push(part(v, { ...v, r1: x.r0 - 1 }));
    if (v.r1 > x.r1) out.push(part(v, { ...v, r0: x.r1 + 1 }));
    if (v.c0 < x.c0) out.push(part(v, { r0: t, r1: b, c0: v.c0, c1: x.c0 - 1 }));
    if (v.c1 > x.c1) out.push(part(v, { r0: t, r1: b, c0: x.c1 + 1, c1: v.c1 }));
    return out;
  });
}
/** phần quy tắc nằm trong vùng chép */
export const validSlice = (list: Valid[] | undefined, x: Rect): Valid[] =>
  (list ?? []).filter((v) => hit(v, x)).map((v) => part(v, { r0: Math.max(v.r0, x.r0), r1: Math.min(v.r1, x.r1), c0: Math.max(v.c0, x.c0), c1: Math.min(v.c1, x.c1) }));
/** dán quy tắc vào vùng đích, lặp theo khuôn vùng chép */
export function validPaste(list: Valid[] | undefined, slice: Valid[], src: Rect, tgt: Rect): Valid[] {
  const out = validClear(list, tgt), H = src.r1 - src.r0 + 1, W = src.c1 - src.c0 + 1;
  for (const v of slice) {
    // quy tắc phủ trọn vùng chép: một vùng đích duy nhất, không chia thành từng mảnh
    if (v.r0 === src.r0 && v.r1 === src.r1 && v.c0 === src.c0 && v.c1 === src.c1) { out.push(part(v, tgt)); continue; }
    for (let r = tgt.r0; r <= tgt.r1; r += H) for (let c = tgt.c0; c <= tgt.c1; c += W) { const dr = r - src.r0, dc = c - src.c0; out.push(part(v, { r0: v.r0 + dr, r1: v.r1 + dr, c0: v.c0 + dc, c1: v.c1 + dc })); }
  }
  return out;
}
/** đặt quy tắc cho một vùng (null = xóa) */
export function setValid(S: SheetData, x: Rect, v: Omit<Valid, keyof Rect> | null) {
  const l = validClear(S.valid, x); if (v) l.push({ ...v, r0: x.r0, c0: x.c0, r1: x.r1, c1: x.c1 });
  if (l.length) S.valid = l; else delete S.valid;
}
