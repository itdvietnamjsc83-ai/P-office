/* Bảng dữ liệu (Phân tích giả định, 31/12/2026): mỗi ô kết quả mang công thức =TABLE(ô nhập theo hàng,ô nhập theo cột); tệp XLSX ghi thành một mục <f t="dataTable"> ở ô đầu.
   Giá trị: tính lại công thức ở mép bảng trên một bản sao của sổ, trong đó ô nhập được thay bằng giá trị thử ở mép hàng, mép cột. */
import { addr, parseAddr, getValue, FErr, type Book, type Val } from '../formula';
import type { Cell, Rect, SheetData } from './model';

export const DT_PART = 'Không thể thay đổi một phần của bảng dữ liệu.';
export const isDt = (v?: string) => !!v && /^=TABLE\(/i.test(v);
export const dtFormula = (row?: string, col?: string) => `=TABLE(${row ?? ''},${col ?? ''})`;
export function parseDt(v?: string): { row?: string; col?: string } | null {
  const m = /^=TABLE\(\s*(\$?[A-Z]{1,3}\$?\d+)?\s*[,;]\s*(\$?[A-Z]{1,3}\$?\d+)?\s*\)$/i.exec(v ?? ''); if (!m || (!m[1] && !m[2])) return null;
  const n = (x?: string) => (x ? x.replace(/\$/g, '').toUpperCase() : undefined);
  return { row: n(m[1]), col: n(m[2]) };
}
/** khối ô kết quả chứa ô (r, c): các ô liền nhau cùng một công thức */
export function dtBlock(raw: (a: string) => string, r: number, c: number): Rect {
  const f = raw(addr(r, c)), same = (y: number, x: number) => y >= 0 && x >= 0 && raw(addr(y, x)) === f;
  let r0 = r, c0 = c, r1 = r, c1 = c;
  while (same(r0 - 1, c)) r0--; while (same(r0, c0 - 1)) c0--; while (same(r1 + 1, c0)) r1++; while (same(r0, c1 + 1)) c1++;
  return { r0, c0, r1, c1 };
}
/** các bảng dữ liệu của trang; full = khối còn nguyên hình chữ nhật */
export function dtBlocks(cells: Record<string, Cell>): { x: Rect; f: string; full: boolean }[] {
  const left = new Set(Object.keys(cells).filter((a) => isDt(cells[a].v))); if (!left.size) return [];
  const out: { x: Rect; f: string; full: boolean }[] = [], raw = (a: string) => cells[a]?.v ?? '';
  while (left.size) {
    const a = left.values().next().value as string, p = parseAddr(a)!, x = dtBlock(raw, p[0], p[1]), f = raw(a); let full = true;
    for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) { const q = addr(r, c); if (raw(q) !== f) full = false; left.delete(q); }
    left.delete(a); out.push({ x, f, full });
  }
  return out;
}
/** sửa làm vỡ một bảng dữ liệu (đổi một phần, chèn hay xóa giữa bảng) */
export function dtBroken(old: SheetData, next: SheetData): boolean {
  if (old.cells === next.cells) return false;
  const a = dtBlocks(old.cells); if (!a.length && !Object.values(next.cells).some((c) => isDt(c.v))) return false;
  const size = (b: { x: Rect }) => `${b.x.r1 - b.x.r0}x${b.x.c1 - b.x.c0}`, have = a.map(size);
  return dtBlocks(next.cells).some((b) => { const i = have.indexOf(size(b)); if (!b.full || i < 0) return true; have.splice(i, 1); return false; });
}
/** sổ giả định: một số ô mang giá trị khác, tính độc lập với sổ thật */
export const whatIf = (book: Book, over: Map<string, string>): Book => ({ ...book, raw: (s, a) => over.get(s + '!' + a) ?? book.raw(s, a) });
const SHADOW = new WeakMap<Book, Map<string, Book>>();
export function dtValue(book: Book, si: number, a: string, depth = 0): Val {
  const p = parseAddr(a), d = parseDt(book.raw(si, a)); if (!p || !d) throw new FErr('#VALUE!');
  if (depth > 3) throw new FErr('#CIRC!');
  const raw = (q: string) => book.raw(si, q), x = dtBlock(raw, p[0], p[1]); if (!x.r0 || !x.c0) throw new FErr('#REF!');
  const at = (q: string): string => { const v = getValue(book, si, q); return typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? String(v) : raw(q).startsWith('=') && v !== '' ? `'${v}` : raw(q); };
  const top = addr(x.r0 - 1, p[1]), side = addr(p[0], x.c0 - 1), over = new Map<string, string>();
  if (d.row) over.set(si + '!' + d.row, at(top)); if (d.col) over.set(si + '!' + d.col, at(side));
  const f = d.row && d.col ? addr(x.r0 - 1, x.c0 - 1) : d.col ? top : side;
  let m = SHADOW.get(book); if (!m) SHADOW.set(book, (m = new Map()));
  const k = JSON.stringify([...over]); let b = m.get(k);
  if (!b) { b = whatIf(book, over); const me: Book = b; b.dataTable = (s, q) => dtValue(me, s, q, depth + 1); m.set(k, b); }
  return getValue(b, si, f);
}
