/* Gõ công thức như Excel: nhận diện tham chiếu trong công thức đang gõ (tô màu + khung màu quanh ô), chế độ "Trỏ"
   (bấm chuột / phím mũi tên để đưa ô, vùng vào công thức), gợi ý hàm theo chữ đang gõ và chú thích cú pháp của hàm
   đang nhập tham số. Chỉ gồm hàm thuần – giao diện ở Sheet.tsx. */
import { parseAddr } from '../formula';

/** Màu tham chiếu theo thứ tự xuất hiện (giống bảng màu Range Finder của Excel) */
export const REF_COLORS = ['#3b6fd8', '#d4382c', '#7e3fb0', '#1f8a3a', '#b8730a', '#c2185b', '#00838f', '#5d4037'];

export type RefTok = {
  start: number; end: number; text: string;
  /** tên trang khi có tiền tố 'Trang'! */
  sheet?: string;
  r0: number; c0: number; r1: number; c1: number;
  /** chỉ số màu (cùng một vùng xuất hiện nhiều lần dùng chung màu) */
  color: number;
};

const REF_RE = /(?:(?:'((?:[^']|'')+)'|([A-Za-zÀ-ỹ_][\wÀ-ỹ.]*))!)?(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?/g;

/** Các tham chiếu ô/vùng trong công thức (bỏ qua chuỗi trong ngoặc kép) */
export function refTokens(f: string): RefTok[] {
  if (!f.startsWith('=')) return [];
  const body = f.replace(/"[^"]*"?/g, (m) => ' '.repeat(m.length));
  const out: RefTok[] = [];
  const keys: string[] = [];
  let m: RegExpExecArray | null;
  REF_RE.lastIndex = 0;
  while ((m = REF_RE.exec(body))) {
    const prev = m.index > 0 ? body[m.index - 1] : '';
    const nextCh = body[m.index + m[0].length] ?? '';
    // một phần của tên dài hơn (TONG1A, SUM2(…), A1B) thì không phải tham chiếu
    if (/[\wÀ-ỹ.$]/.test(prev) || /[\wÀ-ỹ(]/.test(nextCh)) continue;
    const a = parseAddr(m[3].replace(/\$/g, '')), b = m[4] ? parseAddr(m[4].replace(/\$/g, '')) : a;
    if (!a || !b) continue;
    const sheet = (m[1] ?? m[2])?.replace(/''/g, "'");
    const r0 = Math.min(a[0], b[0]), r1 = Math.max(a[0], b[0]), c0 = Math.min(a[1], b[1]), c1 = Math.max(a[1], b[1]);
    const key = `${(sheet ?? '').toLowerCase()}|${r0}|${c0}|${r1}|${c1}`;
    let color = keys.indexOf(key);
    if (color < 0) { keys.push(key); color = keys.length - 1; }
    out.push({ start: m.index, end: m.index + m[0].length, text: f.slice(m.index, m.index + m[0].length), sheet, r0, c0, r1, c1, color: color % REF_COLORS.length });
  }
  return out;
}

/** Con trỏ đứng ở chỗ có thể đưa tham chiếu vào (sau =, (, dấu phẩy, toán tử) – điều kiện vào chế độ Trỏ */
export function canPoint(f: string, caret: number): boolean {
  if (!f.startsWith('=') || caret < 1) return false;
  if (inString(f, caret)) return false;
  let i = caret - 1;
  while (i > 0 && f[i] === ' ') i--;
  return '=(,;+-*/^&<>:'.includes(f[i]);
}

const inString = (f: string, caret: number) => { let q = false; for (let i = 0; i < caret; i++) if (f[i] === '"') q = !q; return q; };

/** Tên hàm (hoặc tên vùng) đang gõ dở tại con trỏ: =SU| → { start: 1, text: 'SU' } */
export function namePrefix(f: string, caret: number): { start: number; text: string } | null {
  if (!f.startsWith('=') || inString(f, caret)) return null;
  let i = caret;
  while (i > 1 && /[A-Za-zÀ-ỹ0-9_.]/.test(f[i - 1])) i--;
  const text = f.slice(i, caret);
  if (!text || !/^[A-Za-zÀ-ỹ_]/.test(text)) return null;
  const before = f[i - 1];
  if (!'=(,;+-*/^&<> '.includes(before)) return null;
  // ngay sau còn chữ (đang sửa giữa từ) thì không gợi ý
  if (/[A-Za-zÀ-ỹ0-9_.(]/.test(f[caret] ?? '')) return null;
  return { start: i, text };
}

/** Hàm đang được nhập tham số tại con trỏ (lồng nhau lấy hàm trong cùng) và thứ tự tham số hiện tại */
export function fnAtCaret(f: string, caret: number): { name: string; arg: number } | null {
  if (!f.startsWith('=')) return null;
  const stack: { name: string; arg: number }[] = [];
  let q = false;
  for (let i = 1; i < caret; i++) {
    const ch = f[i];
    if (ch === '"') { q = !q; continue; }
    if (q) continue;
    if (ch === '(') {
      let j = i; while (j > 1 && /[A-Za-z0-9_.]/.test(f[j - 1])) j--;
      stack.push({ name: f.slice(j, i).toUpperCase(), arg: 0 });
    } else if (ch === ')') stack.pop();
    else if ((ch === ',' || ch === ';') && stack.length) stack[stack.length - 1].arg++;
  }
  const top = stack[stack.length - 1];
  return top && top.name ? top : null;
}

/** Tách cú pháp "VLOOKUP(giá_trị, vùng, cột, [khớp])" thành tên và danh sách tham số */
export function syntaxParts(syntax: string): { name: string; params: string[] } {
  const i = syntax.indexOf('('), j = syntax.lastIndexOf(')');
  const name = i < 0 ? syntax : syntax.slice(0, i);
  const inner = i < 0 || j < i ? '' : syntax.slice(i + 1, j).trim();
  return { name, params: inner ? inner.split(/\s*,\s*/) : [] };
}

/** Chỉ số tham số được tô đậm (tham số cuối "…" lặp lại cho các tham số thừa) */
export function paramIndex(params: string[], arg: number): number {
  if (arg < params.length) return arg;
  const last = params.length - 1;
  if (last >= 0 && params[last].includes('…')) return Math.max(0, last - 1);
  return last;
}

/** Tham chiếu dạng chữ cho vùng (một ô: A1; nhiều ô: A1:B3), có tên trang nếu trỏ sang trang khác */
export function refText(a: [number, number], b: [number, number], colName: (c: number) => string, sheet?: string): string {
  const r0 = Math.min(a[0], b[0]), r1 = Math.max(a[0], b[0]), c0 = Math.min(a[1], b[1]), c1 = Math.max(a[1], b[1]);
  const one = (r: number, c: number) => colName(c) + (r + 1);
  const pre = sheet ? (/^[A-Za-z_][\w.]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`) + '!' : '';
  return pre + (r0 === r1 && c0 === c1 ? one(r0, c0) : `${one(r0, c0)}:${one(r1, c1)}`);
}

/** Cân ngoặc khi nhận công thức (Enter/Tab) như Excel: thiếu ngoặc đóng ở cuối thì tự thêm (=MIN(D2:D13 → =MIN(D2:D13)),
    thừa ngoặc đóng ở cuối thì bỏ (=MIN(D2:D13)) → =MIN(D2:D13), Excel hỏi "chấp nhận sửa"); chuỗi "…" và tên trang '…' bỏ qua.
    Trả về { f, fixed } – fixed: đã sửa gì. */
export function balanceParens(f: string): { f: string; fixed: boolean } {
  if (!f.startsWith('=')) return { f, fixed: false };
  let depth = 0, dq = false, sq = false;
  const extra: number[] = [];
  for (let i = 1; i < f.length; i++) {
    const ch = f[i];
    if (sq) { if (ch === "'") sq = false; continue; }
    if (dq) { if (ch === '"') dq = false; continue; }
    if (ch === '"') dq = true;
    else if (ch === "'") sq = true;
    else if (ch === '(') depth++;
    else if (ch === ')') { if (depth > 0) depth--; else extra.push(i); }
  }
  let out = f;
  // ngoặc đóng thừa: chỉ bỏ khi nằm cuối công thức (sau nó chỉ còn khoảng trắng hoặc ngoặc thừa khác) – chỗ khác để báo lỗi như cũ
  if (extra.length) {
    const tailOk = extra.every((i) => /^[\s)]*$/.test(f.slice(i)));
    if (!tailOk) return { f, fixed: false };
    for (let k = extra.length - 1; k >= 0; k--) out = out.slice(0, extra[k]) + out.slice(extra[k] + 1);
  }
  // chuỗi chưa đóng ngoặc kép: Excel cũng tự đóng
  if (dq) out += '"';
  if (depth > 0) out = out.replace(/\s+$/, '') + ')'.repeat(depth);
  return { f: out, fixed: out !== f };
}
