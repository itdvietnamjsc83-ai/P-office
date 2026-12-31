/* Bộ tính công thức cho bản dựng giao diện P.Office Sheet.
   Hỗ trợ: + - * / ^ & % so sánh, tham chiếu ô, vùng, tham chiếu sheet ('Tháng 1'!D8),
   tham chiếu 3-D ('Tháng 1:Tháng 3'!D8), tên vùng (Name Manager), giá trị lỗi,
   ngày tháng dạng số sê-ri như Excel và khoảng 130 hàm thông dụng (xem FN_CATALOG). */
import { MORE_CATALOG, moreFns } from './formula-more';
import { formatNumber, formatDateCode, formatTextCode, type NumFmtOut } from './numfmt';

export type Val = number | string | boolean;
export class FErr extends Error {}
/** Giá trị lỗi được truyền như tham số (để IFERROR, ISERROR… bắt được) */
export class ErrV { constructor(public e: string) {} }
export type Arr = (Val | ErrV)[] & { rows: number; cols: number; /** góc trên trái khi mảng là một vùng ô (hàng, cột từ 0) */ origin?: [number, number]; /** hằng mảng {1,2,3} hoặc kết quả chỉ từ hằng mảng */ cst?: boolean };
type Arg = Val | Arr | ErrV;

export interface Book {
  names: string[];
  raw: (sheet: number, addr: string) => string;
  /** Tên vùng: tên → tham chiếu, ví dụ Don_gia → 'Tháng 1'!$D$2:$D$13. Tên riêng của một trang tính có khóa «Tên trang!Tên» */
  defs?: Record<string, string>;
  /** Giá trị đã tính đọc từ tệp (dùng khi công thức có hàm chưa hỗ trợ) */
  cached?: (sheet: number, addr: string) => string | undefined;
  /** Ô là công thức mảng của tệp ({=…}): mọi vùng tính từng phần tử, lấy phần tử đầu */
  isArray?: (sheet: number, addr: string) => boolean;
  /** Các ô có công thức của một trang (theo thứ tự hàng → cột) – dùng tính trước khi chuỗi phụ thuộc quá sâu */
  formulas?: (sheet: number) => string[];
  /** Ô cuối có dữ liệu của một trang: [hàng, cột] tính từ 0 (−1 khi trang trống) – để tham chiếu cả cột A:D, cả hàng 1:5
      chỉ duyệt phần có dữ liệu như Excel (không duyệt đủ 1.048.576 hàng) */
  extent?: (sheet: number) => [number, number];
  /** Hàng ẩn (cho SUBTOTAL như Excel): 0 = hiện, 1 = ẩn bằng lệnh Ẩn hoặc thu gọn nhóm, 2 = bị Lọc ẩn */
  rowHidden?: (sheet: number, r: number) => number;
  /** Giá trị một ô của Bảng dữ liệu (công thức =TABLE(…)) */
  dataTable?: (sheet: number, addr: string) => Val;
  /** Các bảng (Định dạng như bảng) của sổ – cho tham chiếu có cấu trúc như Excel: BangNhanSu[Lương], [@Lương], Bang1[#Totals] */
  tables?: TableRef[];
  /** Giá trị lưu sẵn của sổ ngoài: tên '[n]Trang' (như trong công thức) → giá trị ô; undefined khi tệp không có sổ đó */
  external?: (sheet: string, addr: string) => Val | ErrV | undefined | null;
}
/** Chỉ số giả cho trang của sổ ngoài (lớn hơn mọi chỉ số trang thật) */
const EXT_BASE = 1 << 24;
const EXT_NAMES = new WeakMap<Book, string[]>();
function extIndex(book: Book, name: string): number {
  let l = EXT_NAMES.get(book); if (!l) EXT_NAMES.set(book, (l = []));
  const k = name.toLowerCase(); let i = l.indexOf(k);
  if (i < 0) { i = l.length; l.push(k); }
  return EXT_BASE + i;
}
/** bảng dùng cho tham chiếu có cấu trúc: trang si, vùng (gồm hàng tiêu đề/tổng), tên các cột */
export interface TableRef { name: string; si: number; r0: number; c0: number; r1: number; c1: number; header: boolean; total: boolean; cols: string[] }

/* ---------- tham chiếu có cấu trúc (structured reference) của bảng như Excel ----------
   Bang[Cột] (vùng dữ liệu của cột), Bang[[Cột1]:[Cột2]], Bang[#All|#Data|#Headers|#Totals|#This Row], Bang[[#Headers],[Cột]],
   Bang[@Cột] / [@Cột] / [@[Tên có dấu cách]] (ô cùng hàng), [Cột] trong bảng (không ghi tên bảng), Bang (cả vùng dữ liệu).
   Được đổi sang tham chiếu A1 trước khi tính, nên mọi hàm dùng được như vùng bình thường. Ký tự ' trong tên cột là ký tự thoát. */
const unesc = (x: string) => x.replace(/'(.)/g, '$1').trim();
/** tìm ] khớp với [ ở vị trí i (bỏ qua ký tự sau dấu thoát ') */
function closeBracket(src: string, i: number): number {
  let d = 0;
  for (let j = i; j < src.length; j++) {
    const ch = src[j];
    if (ch === "'") { j++; continue; }
    if (ch === '[') d++;
    else if (ch === ']') { d--; if (d === 0) return j; }
  }
  return -1;
}
/** phần trong ngoặc của tham chiếu có cấu trúc → vùng A1 (hoặc '#REF!' / '#VALUE!') */
function structRange(t: TableRef, inner: string, here: [number, number] | null, cur: number): string {
  const specs: string[] = []; const cols: string[][] = []; let thisRow = false;
  let s = inner.trim();
  if (s.startsWith('@')) { thisRow = true; s = s.slice(1).trim(); }
  if (s.startsWith('[')) {
    // [[#Headers],[Cột1]:[Cột2]] – các mục cách nhau bởi dấu phẩy ở mức ngoài
    let i = 0;
    while (i < s.length) {
      if (s[i] !== '[') { i++; continue; }
      const j = closeBracket(s, i); if (j < 0) return '#REF!';
      const a = unesc(s.slice(i + 1, j)); i = j + 1;
      while (s[i] === ' ') i++;
      if (s[i] === ':' ) { i++; while (s[i] === ' ') i++; const k = closeBracket(s, i); if (k < 0) return '#REF!'; cols.push([a, unesc(s.slice(i + 1, k))]); i = k + 1; continue; }
      if (a.startsWith('#')) specs.push(a.toLowerCase()); else cols.push([a]);
    }
  } else if (s) { if (s.startsWith('#')) specs.push(unesc(s).toLowerCase()); else cols.push([unesc(s)]); }
  if (specs.includes('#this row')) thisRow = true;
  const d0 = t.header ? t.r0 + 1 : t.r0, d1 = t.total ? t.r1 - 1 : t.r1;
  let ra = d0, rb = d1;
  if (thisRow) {
    if (!here || here[0] < d0 || here[0] > d1) return '#VALUE!';
    ra = rb = here[0];
  } else if (specs.length) {
    const has = (k: string) => specs.includes(k);
    if (has('#all')) { ra = t.r0; rb = t.r1; }
    else {
      const parts: [number, number][] = [];
      if (has('#headers')) { if (!t.header) return '#REF!'; parts.push([t.r0, t.r0]); }
      if (has('#data')) parts.push([d0, d1]);
      if (has('#totals')) { if (!t.total) return '#REF!'; parts.push([t.r1, t.r1]); }
      if (!parts.length) return '#REF!';
      ra = Math.min(...parts.map((x) => x[0])); rb = Math.max(...parts.map((x) => x[1]));
    }
  }
  let ca = t.c0, cb = t.c1;
  if (cols.length) {
    const idx = (n: string) => t.cols.findIndex((x) => x.trim().toLowerCase() === n.toLowerCase());
    const ks = cols.flat().map(idx);
    if (ks.some((k) => k < 0)) return '#REF!';
    ca = t.c0 + Math.min(...ks); cb = t.c0 + Math.max(...ks);
  }
  if (rb < ra) return '#REF!';
  const q = t.si === cur ? '' : '#SHEET#';
  const one = addr(ra, ca), two = addr(rb, cb);
  return q + (one === two ? one : `${one}:${two}`);
}
/** Đổi mọi tham chiếu có cấu trúc trong công thức sang A1 (sheet: trang của ô công thức, here: địa chỉ ô) */
export function resolveStructured(f: string, book: Book, sheet: number, here?: string): string {
  const tbls = book.tables;
  if (!tbls?.length || (!f.includes('[') && !tbls.some((t) => t.name && f.toLowerCase().includes(t.name.toLowerCase())))) return f;
  const hp = here ? parseAddr(here) : null;
  const sheetQ = (si: number) => "'" + (book.names[si] ?? '').replace(/'/g, "''") + "'!";
  const byName = (n: string) => tbls.find((t) => t.name && t.name.toLowerCase() === n.toLowerCase());
  let out = '', i = 0;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"' || ch === "'") { // chuỗi và tên trang trong nháy: giữ nguyên
      let j = i + 1; while (j < f.length && !(f[j] === ch && f[j + 1] !== ch)) j += f[j] === ch ? 2 : 1;
      out += f.slice(i, j + 1); i = j + 1; continue;
    }
    const prev = i > 0 ? f[i - 1] : '';
    const wordStart = !/[\wÀ-ỹ.$]/.test(prev);
    if (ch === '[' && wordStart) {
      // [Cột] / [@Cột] không ghi tên bảng: bảng chứa ô công thức
      const j = closeBracket(f, i);
      const t = hp ? tbls.find((x) => x.si === sheet && hp[0] >= x.r0 && hp[0] <= x.r1 && hp[1] >= x.c0 && hp[1] <= x.c1) : undefined;
      if (j < 0 || !t) { out += '#REF!'; i = j < 0 ? f.length : j + 1; continue; }
      out += structRange(t, f.slice(i + 1, j), hp, sheet).replace('#SHEET#', sheetQ(t.si)); i = j + 1; continue;
    }
    if (wordStart && /[A-Za-zÀ-ỹ_]/.test(ch)) {
      const m = /^[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*/.exec(f.slice(i))!;
      const nm = m[0], after = f[i + nm.length];
      const t = after !== '(' && after !== '!' ? byName(nm) : undefined;
      if (t) {
        if (after === '[') {
          const j = closeBracket(f, i + nm.length);
          if (j < 0) { out += '#REF!'; i = f.length; continue; }
          out += structRange(t, f.slice(i + nm.length + 1, j), hp, sheet).replace('#SHEET#', sheetQ(t.si)); i = j + 1; continue;
        }
        out += structRange(t, '', hp, sheet).replace('#SHEET#', sheetQ(t.si)); i += nm.length; continue;
      }
      out += nm; i += nm.length; continue;
    }
    out += ch; i++;
  }
  return out;
}
/** Đổi tên cột (tiêu đề bảng) hoặc tên bảng trong các tham chiếu có cấu trúc của một công thức (Excel tự sửa công thức khi đổi tên) */
export function renameStructured(f: string, table: string, from: { col?: string; table?: string }, to: string, inTable: boolean): string {
  if (!f.startsWith('=') || (!f.includes('[') && !from.table)) return f;
  const esc = (x: string) => x.replace(/[\[\]#'@]/g, "'$&");
  const same = (x: string) => from.col !== undefined && unesc(x).toLowerCase() === from.col.toLowerCase();
  const fixInner = (inner: string): string => {
    if (from.col === undefined) return inner;
    const at = inner.trimStart().startsWith('@') ? '@' : '', body = at ? inner.trimStart().slice(1) : inner;
    if (!body.includes('[')) return same(body) ? at + esc(to) : inner;
    let o = at, k = 0;
    while (k < body.length) {
      if (body[k] !== '[') { o += body[k++]; continue; }
      const z = closeBracket(body, k); if (z < 0) return inner;
      const x = body.slice(k + 1, z); o += '[' + (!x.startsWith('#') && same(x) ? esc(to) : x) + ']'; k = z + 1;
    }
    return o;
  };
  let out = '', i = 0;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"' || ch === "'") { let j = i + 1; while (j < f.length && !(f[j] === ch && f[j + 1] !== ch)) j += f[j] === ch ? 2 : 1; out += f.slice(i, j + 1); i = j + 1; continue; }
    const prev = i > 0 ? f[i - 1] : '';
    const wordStart = !/[\wÀ-ỹ.$]/.test(prev);
    if (ch === '[' && wordStart) { const j = closeBracket(f, i); if (j < 0) { out += f.slice(i); break; } const inner = f.slice(i + 1, j); out += '[' + (inTable ? fixInner(inner) : inner) + ']'; i = j + 1; continue; }
    if (wordStart && /[A-Za-zÀ-ỹ_]/.test(ch)) {
      const m = /^[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*/.exec(f.slice(i))!; const nm = m[0], after = f[i + nm.length];
      if (nm.toLowerCase() === table.toLowerCase() && after !== '(' && after !== '!') {
        out += from.table !== undefined ? to : nm; i += nm.length;
        if (f[i] === '[') { const j = closeBracket(f, i); if (j < 0) { out += f.slice(i); break; } const inner = f.slice(i + 1, j); out += '[' + fixInner(inner) + ']'; i = j + 1; }
        continue;
      }
      out += nm; i += nm.length; continue;
    }
    out += ch; i++;
  }
  return out;
}


/* ---------- bộ nhớ đệm tính toán (sổ hàng trăm nghìn công thức) ----------
   Mỗi đối tượng Book là một "phiên bản" bất biến của sổ (Sheet tạo Book mới mỗi khi dữ liệu đổi), nên kết quả của từng ô,
   của từng vùng (VLOOKUP, SUMIF… dùng chung một vùng lớn) được nhớ theo Book: mỗi ô chỉ tính một lần cho mỗi phiên bản,
   không tính lại cả chuỗi phụ thuộc mỗi lần vẽ ô (trước đây mở sổ ~125.000 công thức liên kết chéo bị treo > 2 phút). */
/* Tính lại từng phần như Excel: khi tính một ô công thức, ghi lại các ô và vùng nó đọc (đồ thị phụ thuộc ngược).
   Sửa một ô → carryMemo chuyển bộ nhớ sang phiên bản sổ mới và chỉ xóa kết quả của các ô bị ảnh hưởng (lan theo đồ thị),
   các ô khác giữ nguyên kết quả – sửa một ô trong sổ 125.000 công thức không phải tính lại cả sổ. */
type RangeDep = { s1: number; s2: number; ra: number; rb: number; ca: number; cb: number; rk: string; who: Set<string> };
type Memo = {
  vals: Map<string, Val | ErrV>; ranges: Map<string, Arr>; sig?: string; warmed?: boolean;
  /** ô → các ô công thức đọc trực tiếp ô đó (một chuỗi khi chỉ có một ô, để đỡ tốn bộ nhớ) */
  rdeps: Map<string, string | Set<string>>;
  /** vùng đã đọc (theo khóa vùng) và chỉ mục theo khối 256 hàng của từng cột để tìm nhanh vùng chứa một ô */
  rdIdx: Map<string, RangeDep>; buckets: Map<string, RangeDep[]>;
  /** ô có hàm biến động (NOW, TODAY, RAND…) – luôn tính lại sau mỗi lần sửa */
  volatile: Set<string>;
  /** ô mà Excel phải lưu là công thức mảng ({=…}) mới ra cùng kết quả */
  arr: Set<string>;
  /** sổ có tên riêng của trang tính */
  scoped?: boolean;
};
const MEMO = new WeakMap<Book, Memo>();
const memoOf = (book: Book): Memo => { let m = MEMO.get(book); if (!m) { m = { vals: new Map(), ranges: new Map(), rdeps: new Map(), rdIdx: new Map(), buckets: new Map(), volatile: new Set(), arr: new Set() }; MEMO.set(book, m); } return m; };
const VOLATILE = new Set(['OFFSET', 'INDIRECT', 'NOW', 'TODAY', 'RAND', 'RANDBETWEEN']);
const BLK = 8; // khối 2^8 = 256 hàng
/** Vùng dài hơn ngần này hàng (cột) coi là cả cột (cả hàng): chỉ duyệt tới ô cuối có dữ liệu của sổ */
const BIG_ROWS = 65536, BIG_COLS = 1024;
const noteCell = (m: Memo, target: string, who: string) => {
  const d = m.rdeps.get(target);
  if (d === undefined) m.rdeps.set(target, who);
  else if (typeof d === 'string') { if (d !== who) m.rdeps.set(target, new Set([d, who])); }
  else d.add(who);
};
const noteRange = (m: Memo, s1: number, s2: number, ra: number, rb: number, ca: number, cb: number, rk: string, who: string | undefined) => {
  let rd = m.rdIdx.get(rk);
  if (!rd) {
    rd = { s1: Math.min(s1, s2), s2: Math.max(s1, s2), ra, rb, ca, cb, rk, who: new Set() };
    m.rdIdx.set(rk, rd);
    const put = (bk: string) => { const l = m.buckets.get(bk); if (l) l.push(rd!); else m.buckets.set(bk, [rd!]); };
    // cả cột (A:D) / cả hàng (1:5): ghi theo cột / theo khối hàng, không ghi từng khối của 1.048.576 hàng
    const wr = rb - ra + 1 > BIG_ROWS, wc = cb - ca + 1 > BIG_COLS;
    for (let s = rd.s1; s <= rd.s2; s++) {
      if (wr && wc) put(s + ':*:*');
      else if (wr) for (let c = ca; c <= cb; c++) put(s + ':' + c + ':*');
      else if (wc) for (let b = ra >> BLK; b <= rb >> BLK; b++) put(s + ':*:' + b);
      else for (let c = ca; c <= cb; c++) for (let b = ra >> BLK; b <= rb >> BLK; b++) put(s + ':' + c + ':' + b);
    }
  }
  if (who) rd.who.add(who);
};
/** Chuyển kết quả đã tính của sổ cũ sang sổ mới (cùng tên trang, cùng tên vùng), bỏ kết quả của các ô đã đổi nội dung
    (khóa "trang!A1") và mọi ô phụ thuộc vào chúng. */
export function carryMemo(prev: Book, next: Book, changed: string[]): void {
  const m = MEMO.get(prev);
  if (!m || MEMO.has(next)) return;
  const en = EXT_NAMES.get(prev); if (en) EXT_NAMES.set(next, en); // chỉ số trang sổ ngoài nằm trong khóa bộ nhớ
  MEMO.delete(prev);
  m.sig = undefined;
  const queue = changed.slice();
  if (m.volatile.size) { m.volatile.forEach((k) => queue.push(k)); m.volatile = new Set(); }
  if (queue.length) m.warmed = false;
  const seen = new Set<string>();
  while (queue.length) {
    const k = queue.pop()!;
    if (seen.has(k)) continue;
    seen.add(k);
    m.vals.delete(k);
    const d = m.rdeps.get(k);
    if (d !== undefined) { if (typeof d === 'string') queue.push(d); else d.forEach((x) => queue.push(x)); m.rdeps.delete(k); }
    const i = k.indexOf('!'), si = +k.slice(0, i), pa = parseAddr(k.slice(i + 1));
    if (!pa) continue;
    for (const bk of [si + ':' + pa[1] + ':' + (pa[0] >> BLK), si + ':' + pa[1] + ':*', si + ':*:' + (pa[0] >> BLK), si + ':*:*']) {
      const l = m.buckets.get(bk);
      if (l) for (const rd of l) {
        if (pa[0] < rd.ra || pa[0] > rd.rb || pa[1] < rd.ca || pa[1] > rd.cb || si < rd.s1 || si > rd.s2) continue;
        m.ranges.delete(rd.rk);
        if (rd.who.size) { rd.who.forEach((x) => queue.push(x)); rd.who = new Set(); }
      }
    }
  }
  MEMO.set(next, m);
}
/** Mã từ tố (token) của công thức – dùng lại giữa các phiên bản sổ khi tên trang/tên vùng không đổi */
const TOK_CACHE = new Map<string, Tok[]>();
/** Không còn trang tính nào mở: bỏ công thức đã phân tích sẵn */
export const dropFormulaCache = () => { TOK_CACHE.clear(); SIG_IDS.clear(); };
/* Chữ ký (tên trang + tên vùng) đổi thành số ngắn: sổ có hàng chục nghìn tên vùng (tệp dự toán thường kéo theo 37.000 tên #REF!)
   từng làm khóa bộ đệm dài ~1 MB, ghép chuỗi mỗi lần đọc công thức → mở trang tính mất vài giây. */
const SIG_IDS = new Map<string, string>();
const sigOf = (book: Book) => {
  const m = memoOf(book);
  if (m.sig === undefined) {
    const full = book.names.join('\u0001') + '\u0002' + (book.defs ? Object.entries(book.defs).map(([k, v]) => k + '=' + v).join('\u0001') : '');
    let id = SIG_IDS.get(full); if (id === undefined) { if (SIG_IDS.size > 200) SIG_IDS.clear(); id = String(SIG_IDS.size + 1) + '#' + Math.random().toString(36).slice(2, 6); SIG_IDS.set(full, id); }
    m.sig = id;
  }
  return m.sig;
};
function tokensOf(src: string, book: Book, home: number): Tok[] {
  const m = memoOf(book); if (m.scoped === undefined) m.scoped = Object.keys(book.defs ?? {}).some((k) => k.includes('!'));
  const key = sigOf(book) + (m.scoped ? '\u0004' + home : '') + '\u0003' + src;
  let t = TOK_CACHE.get(key);
  if (!t) { t = tokenize(src, book, 0, home); if (TOK_CACHE.size > 400000) TOK_CACHE.clear(); TOK_CACHE.set(key, t); }
  return t;
}

export const colName = (c: number) => {
  let s = '';
  c++;
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
};
export const addr = (r: number, c: number) => colName(c) + (r + 1);
export const parseAddr = (a: string): [number, number] | null => {
  const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(a.toUpperCase());
  if (!m) return null;
  let c = 0;
  for (const ch of m[1]) c = c * 26 + (ch.charCodeAt(0) - 64);
  return [+m[2] - 1, c - 1];
};

/* ---------- ngày tháng: số sê-ri như Excel (1 = 01/01/1900) ---------- */
const EPOCH = Date.UTC(1899, 11, 30);
// 1 = 01/01/1900; Excel có ngày 29/02/1900 không có thật nên các ngày trước 01/03/1900 lệch một
export const toSerial = (y: number, m: number, d: number) => { const s = (Date.UTC(y, m - 1, d) - EPOCH) / 86400000; return s <= 60 ? s - 1 : s; };
export const fromSerial = (s: number) => { const n = Math.floor(s); return new Date(EPOCH + (n < 60 ? n + 1 : n) * 86400000); };
/** Nhận dạng chuỗi ngày dd/mm/yyyy (hoặc d-m-yyyy) */
export const parseDate = (t: string): number | null => {
  const m = /^\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})\s*$/.exec(t);
  if (!m) return null;
  const d = +m[1], mo = +m[2], y = +m[3];
  // 30/02/2025 không phải ngày: để nguyên chữ như Excel
  if (mo < 1 || mo > 12 || d < 1 || d > new Date(Date.UTC(y, mo, 0)).getUTCDate()) return null;
  return toSerial(y, mo, d);
};

type Tok = { t: 'num' | 'str' | 'ref' | 'fn' | 'op' | '(' | ')' | ',' | 'arr'; v: string; sheet?: string; sheet2?: string; to?: string };

/** khóa của tên vùng khi dùng ở trang home: tên riêng của trang đó trước, rồi tên của cả sổ */
export function defKey(book: Pick<Book, 'defs' | 'names'>, name: string, home?: number | string): string | undefined {
  const ks = Object.keys(book.defs ?? {}), n = name.toLowerCase(), h = typeof home === 'number' ? book.names[home] : home;
  return (h !== undefined ? ks.find((k) => k.toLowerCase() === h.toLowerCase() + '!' + n) : undefined) ?? ks.find((k) => k.toLowerCase() === n);
}
function tokenize(src: string, book: Book, depth = 0, home?: number): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  const refRe = /^\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?(?![\wÀ-ỹ])/;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (/[0-9.]/.test(ch) && !/^\d+:\$?\d+(?![\wÀ-ỹ.(])/.test(src.slice(i, i + 24))) {
      const m = /^\d*\.?\d+([eE][-+]?\d+)?/.exec(src.slice(i))!;
      out.push({ t: 'num', v: m[0] }); i += m[0].length; continue;
    }
    if (ch === '"') {
      let j = i + 1, s = '';
      for (;;) {
        const k = src.indexOf('"', j);
        if (k < 0) throw new FErr('#VALUE!');
        s += src.slice(j, k);
        if (src[k + 1] === '"') { s += '"'; j = k + 2; continue; }
        j = k + 1; break;
      }
      out.push({ t: 'str', v: s }); i = j; continue;
    }
    if (ch === '#') {
      const m = /^#(DIV\/0!|N\/A|NAME\?|REF!|VALUE!|NUM!|NULL!)/.exec(src.slice(i));
      if (m) { out.push({ t: 'str', v: '\u0000' + m[0] }); i += m[0].length; continue; }
    }
    // tham chiếu có tên sheet
    let sheet: string | undefined, sheet2: string | undefined;
    let rest = src.slice(i);
    const q = /^'((?:[^']|'')+)'!/.exec(rest) || /^([A-Za-zÀ-ỹ_][\wÀ-ỹ]*(?::[A-Za-zÀ-ỹ_][\wÀ-ỹ]*)?)!/.exec(rest);
    if (q) {
      [sheet, sheet2] = q[1].replace(/''/g, "'").split(':');
      i += q[0].length; rest = src.slice(i);
    }
    const r = refRe.exec(rest);
    if (r && !/^[A-Za-z]+\(/.test(rest)) {
      const [a, b] = r[0].toUpperCase().replace(/\$/g, '').split(':');
      out.push({ t: 'ref', v: a, to: b, sheet, sheet2 }); i += r[0].length; continue;
    }
    // cả cột A:D, $A:$D và cả hàng 1:5, $2:$2 như Excel
    const wc = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![\wÀ-ỹ(])/.exec(rest);
    if (wc && colIndex(wc[1].toUpperCase()) < XL_COLS && colIndex(wc[2].toUpperCase()) < XL_COLS) {
      out.push({ t: 'ref', v: wc[1].toUpperCase() + '1', to: wc[2].toUpperCase() + XL_ROWS, sheet, sheet2 }); i += wc[0].length; continue;
    }
    const wr = /^\$?(\d+):\$?(\d+)(?![\wÀ-ỹ.(])/.exec(rest);
    if (wr && +wr[1] >= 1 && +wr[2] >= 1 && +wr[1] <= XL_ROWS && +wr[2] <= XL_ROWS) {
      out.push({ t: 'ref', v: 'A' + wr[1], to: 'XFD' + wr[2], sheet, sheet2 }); i += wr[0].length; continue;
    }
    if (sheet) {
      const q2 = /^[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*(?!\s*\()/.exec(rest), key = q2 && !sheet2 && depth <= 4 ? defKey(book, q2[0], sheet) : undefined;
      if (!key) throw new FErr('#REF!');
      out.push({ t: '(', v: '(' }, ...tokenize(book.defs![key].replace(/^=/, ''), book, depth + 1, home), { t: ')', v: ')' }); i += q2![0].length; continue;
    }
    const f = /^[A-Za-z][A-Za-z0-9.]*(?=\s*\()/.exec(rest);
    if (f) { out.push({ t: 'fn', v: f[0].toUpperCase() }); i += f[0].length; continue; }
    const b = /^(TRUE|FALSE)(?![\wÀ-ỹ])/i.exec(rest);
    if (b) { out.push({ t: 'num', v: b[0].toUpperCase() }); i += b[0].length; continue; }
    const nm = /^[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*/.exec(rest);
    if (nm) {
      const key = defKey(book, nm[0], home);
      if (!key || depth > 4) throw new FErr('#NAME?');
      out.push({ t: '(', v: '(' }, ...tokenize(book.defs![key].replace(/^=/, ''), book, depth + 1, home), { t: ')', v: ')' });
      i += nm[0].length; continue;
    }
    const op = /^(<=|>=|<>|[-+*/^&=<>%])/.exec(rest);
    if (op) { out.push({ t: 'op', v: op[0] }); i += op[0].length; continue; }
    if (ch === '(' || ch === ')') { out.push({ t: ch, v: ch }); i++; continue; }
    // hằng mảng {1,2;3,4}: dấu phẩy ngăn cột, dấu chấm phẩy ngăn hàng
    if (ch === '{') {
      const m = /^\{((?:"(?:[^"]|"")*"|[^"}])*)\}/.exec(rest); if (!m) throw new FErr('#VALUE!');
      out.push({ t: 'arr', v: m[1] }); i += m[0].length; continue;
    }
    if (ch === ',' || ch === ';') { out.push({ t: ',', v: ',' }); i++; continue; }
    throw new FErr('#NAME?');
  }
  return out;
}

/* ---------- tiện ích dùng cho các hàm ---------- */
const isErr = (v: unknown): v is ErrV => v instanceof ErrV;
const isArr = (v: unknown): v is Arr => Array.isArray(v);
const mkArr = (vals: (Val | ErrV)[], rows: number, cols: number): Arr => Object.assign(vals, { rows, cols });
const raise = (v: ErrV): never => { throw new FErr(v.e); };
/** Giá trị trung gian của biểu thức: một giá trị hoặc một mảng (vùng, kết quả phép toán trên vùng) */
type V = Val | Arr;
const NA = new ErrV('#N/A');
/** phần tử (i, j) của mảng khi mở rộng theo kích thước chung (một hàng/một cột được lặp lại, ngoài cỡ → #N/A như Excel) */
const cellOf = (a: Arr, i: number, j: number): Val | ErrV => {
  const ii = a.rows === 1 ? 0 : i, jj = a.cols === 1 ? 0 : j;
  return ii < a.rows && jj < a.cols ? a[ii * a.cols + jj] : NA;
};
const safe = (f: () => Val): Val | ErrV => { try { return f(); } catch (e) { if (e instanceof FErr) return new ErrV(e.message); throw e; } };
const lift1 = (v: V, f: (a: Val) => Val): V => {
  if (!isArr(v)) return f(v);
  const res = mkArr(v.map((x) => (isErr(x) ? x : safe(() => f(x)))), v.rows, v.cols);
  if (v.origin) res.origin = v.origin;
  return res;
};
const lift2 = (l: V, r: V, f: (a: Val, b: Val) => Val): V => {
  if (!isArr(l) && !isArr(r)) return f(l, r);
  const L = isArr(l) ? l : mkArr([l], 1, 1), R = isArr(r) ? r : mkArr([r], 1, 1);
  const rows = Math.max(L.rows, R.rows), cols = Math.max(L.cols, R.cols);
  const out: (Val | ErrV)[] = new Array(rows * cols);
  for (let i = 0; i < rows; i++)
    for (let j = 0; j < cols; j++) {
      const a = cellOf(L, i, j), b = cellOf(R, i, j);
      out[i * cols + j] = isErr(a) ? a : isErr(b) ? b : safe(() => f(a, b));
    }
  const res = mkArr(out, rows, cols);
  const o = (L.rows === rows && L.cols === cols && L.origin) || (R.rows === rows && R.cols === cols && R.origin);
  if (o) res.origin = o;
  return res;
};
const flat = (args: Arg[]): (Val | ErrV)[] => args.flatMap((a) => (isArr(a) ? [...a] : [a]));
const num = (v: Arg | undefined): number => {
  if (v === undefined) return 0;
  if (isErr(v)) return raise(v) as never;
  if (isArr(v)) return num(v[0]);
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === '') return 0;
  const d = parseDate(v);
  if (d !== null) return d;
  let n = Number(v.replace(/\s/g, ''));
  // chữ số kiểu Việt Nam "0,956" / "1.234,5" (do & hay CONCATENATE ghép ra) vẫn đổi lại được thành số
  if (isNaN(n) && /^\s*-?[\d.]*\d,\d+\s*$/.test(v)) n = Number(v.replace(/\s|\./g, '').replace(',', '.'));
  if (isNaN(n)) throw new FErr('#VALUE!');
  return n;
};
/** VALUE: chữ → số theo cách viết Việt Nam (1.234,5 · 15,5% · 1.000 ₫ · 24/12/2026 · 8:30 · 24/12/2026 8:30); chữ khác là #VALUE! như Excel */
const valueOf = (v: Arg | undefined): number => {
  if (typeof v !== 'string') return num(v);
  let t = v.trim(); if (!t) throw new FErr('#VALUE!');
  const m = /^(?:(\d{1,4}[/-]\d{1,2}[/-]\d{1,4})\s*)?(?:(\d{1,2}):(\d{2})(?::(\d{2}(?:[.,]\d+)?))?\s*(SA|CH|AM|PM)?)?$/i.exec(t);
  if (m) {
    const d = m[1] ? parseDate(m[1]) : 0; if (d === null) throw new FErr('#VALUE!');
    let h = +(m[2] ?? 0); if (/CH|PM/i.test(m[5] ?? '') && h < 12) h += 12; if (/SA|AM/i.test(m[5] ?? '') && h === 12) h = 0;
    return d + (h * 3600 + +(m[3] ?? 0) * 60 + +(m[4] ?? '0').replace(',', '.')) / 86400;
  }
  let k = 1; if (/^\(.*\)$/.test(t)) { t = t.slice(1, -1); k = -1; }
  t = t.replace(/[₫$€£]|\s|\u00a0|(VNĐ|VND|đồng|đ)$/gi, ''); if (/^[^%]*%$/.test(t)) { t = t.slice(0, -1); k /= 100; }
  if (/^[-+]?\d{1,3}(\.\d{3})+(,\d*)?$/.test(t)) t = t.replace(/\./g, '');
  else if (/^[-+]?\d{1,3}(,\d{3})+\.\d+$/.test(t)) t = t.replace(/,/g, '');
  t = t.replace(',', '.'); if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(t)) throw new FErr('#VALUE!');
  return k === 1 ? Number(t) : +(Number(t) * k).toPrecision(15);
};
/** đổi mã định dạng kiểu Việt Nam sang mã chuẩn (đổi chỗ "." và ","), bỏ qua phần trong nháy kép, ngoặc vuông, sau dấu \ */
const viCode = (c: string): string => {
  const bare = c.replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''); if (/[dmyhs]/i.test(bare) || usCode(bare)) return c;
  return c.replace(/("[^"]*"|\[[^\]]*\]|\\.)|([.,])/g, (_m, keep: string, sep: string) => keep ?? (sep === '.' ? ',' : '.'));
};
/** Mã viết kiểu Mỹ nhận ra chắc chắn nhờ dấu nhóm hàng nghìn: "#,##0", "#,##0.00". Mã chỉ có dấu chấm ("0.0%") theo đúng Excel tiếng Việt:
    chấm là dấu nhóm */
const usCode = (bare: string): boolean => {
  const x = bare.split(';')[0], d = x.lastIndexOf('.'), c = x.lastIndexOf(',');
  return d >= 0 && c >= 0 ? d > c : c >= 0 && /#,[#0]{2}[0#](?![#0])/.test(x);
};
const str = (v: Arg | undefined): string => {
  if (v === undefined) return '';
  if (isErr(v)) raise(v);
  if (isArr(v)) return str(v[0]);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  // số đổi thành chữ (&, CONCATENATE…) như Excel tiếng Việt: 15 chữ số có nghĩa, dấu thập phân là dấu phẩy (0,956)
  if (typeof v === 'number') return numText(v);
  return String(v);
};
export const numText = (v: number): string => {
  if (!isFinite(v)) return String(v);
  return String(Number(v.toPrecision(15))).replace('.', ',');
};
const truthy = (v: Arg | undefined): boolean => {
  if (isErr(v)) raise(v);
  if (isArr(v)) return truthy(v[0]);
  if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE' || u === '') return false; throw new FErr('#VALUE!'); }
  return !!v;
};
/** Số trong tham số: số trực tiếp được ép kiểu, trong vùng chỉ lấy ô kiểu số */
const nums = (args: Arg[]): number[] => {
  const out: number[] = [];
  args.forEach((a) => {
    if (isArr(a)) a.forEach((x) => { if (isErr(x)) raise(x); if (typeof x === 'number') out.push(x); });
    else if (a !== undefined) out.push(num(a));
  });
  return out;
};
/* So sánh chữ không phân biệt hoa thường theo tiếng Việt. Dùng chung một Intl.Collator: localeCompare(…, 'vi', {…})
   tạo bộ so sánh mới mỗi lần gọi – SUMPRODUCT(('Dữ liệu'!D2:D20001=A2)*…) 50 hàng từng mất gần 3 phút. */
const VI_COLL = new Intl.Collator('vi', { sensitivity: 'base' });
const viCmp = (a: string, b: string) => (a === b ? 0 : VI_COLL.compare(a, b));
const arr = (a: Arg | undefined): Arr => (isArr(a) ? a : mkArr([a ?? ''], 1, 1));
const at = (a: Arr, r: number, c: number) => a[r * a.cols + c];
/** So sánh số tới 15 chữ số có nghĩa như Excel: 0,1+0,2 = 0,3 */
const cmpNum = (x: number, y: number): number => { const d = x - y; return d === 0 || Math.abs(d) > Math.abs(x) * 1e-14 ? d : x.toPrecision(15) === y.toPrecision(15) ? 0 : d; };
/** Cộng, trừ hai số gần triệt tiêu: phần dư do số nhị phân (1-0,9-0,1) là 0 */
const nearZero = (r: number, a: number) => (r !== 0 && Math.abs(r) < Math.abs(a) * 1.8e-15 ? 0 : r);
const eq = (x: Val | ErrV, y: Val | ErrV) => {
  if (isErr(x) || isErr(y)) return false;
  if (typeof x === 'number' && typeof y === 'number') return cmpNum(x, y) === 0;
  if (typeof x === 'string' && typeof y === 'string') return x === y || x.toLocaleLowerCase('vi') === y.toLocaleLowerCase('vi');
  if (typeof y === 'number' && typeof x === 'string' && x !== '') return Number(x) === y || parseDate(x) === y;
  if (typeof x === 'number' && typeof y === 'string' && y !== '') return Number(y) === x || parseDate(y) === x;
  return x === y;
};
const cmpV = (x: Val | ErrV, y: Val | ErrV): number => {
  if (typeof x === 'number' && typeof y === 'number') return cmpNum(x, y);
  if (typeof x === 'number') return -1;
  if (typeof y === 'number') return 1;
  return viCmp(String(x), String(y));
};
const wild = (pat: string) => new RegExp('^' + pat.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'i');
/** Điều kiện kiểu Excel: 5, ">5", "<>x", "Máy*", ">=01/01/2026" */
export function criteria(c: Val | ErrV): (v: Val | ErrV) => boolean {
  if (isErr(c)) return raise(c) as never;
  if (typeof c === 'number' || typeof c === 'boolean') return (v) => eq(v, c as Val);
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(c)!;
  const op = m[1] ?? '=', rhs = m[2];
  const n = rhs.trim() !== '' && !isNaN(Number(rhs)) ? Number(rhs) : parseDate(rhs);
  if (n !== null && n !== undefined) {
    return (v) => {
      const x = typeof v === 'number' ? v : typeof v === 'string' && v.trim() !== '' && !isNaN(Number(v)) ? Number(v) : typeof v === 'string' ? parseDate(v) : null;
      if (x === null) return op === '<>';
      const k = cmpNum(x, n); return op === '=' ? k === 0 : op === '<>' ? k !== 0 : op === '<' ? k < 0 : op === '>' ? k > 0 : op === '<=' ? k <= 0 : k >= 0;
    };
  }
  if (op === '=' || op === '<>') {
    const re = wild(rhs);
    return (v) => { if (isErr(v)) return false; const t = typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v); const hit = rhs === '' ? t === '' : re.test(t); return op === '=' ? hit : !hit; };
  }
  return (v) => { if (typeof v !== 'string' || v === '') return false; const k = viCmp(v, rhs); return op === '<' ? k < 0 : op === '>' ? k > 0 : op === '<=' ? k <= 0 : k >= 0; };
}
/** Chỉ số các ô thỏa mọi cặp (vùng, điều kiện) */
const matchIdx = (pairs: Arg[]): number[] => {
  if (pairs.length < 2 || pairs.length % 2) throw new FErr('#VALUE!');
  const ranges = pairs.filter((_, i) => i % 2 === 0).map(arr);
  const tests = pairs.filter((_, i) => i % 2 === 1).map((c) => criteria(isArr(c) ? c[0] : (c as Val)));
  const n = ranges[0].length;
  if (ranges.some((r) => r.length !== n)) throw new FErr('#VALUE!');
  // điều kiện "bằng" trên vùng lớn: lấy ứng viên từ chỉ mục, các điều kiện còn lại lọc tiếp
  if (n >= IDX_MIN) {
    const crit = pairs.filter((_, i) => i % 2 === 1).map((c) => (isArr(c) ? c[0] : c) as Val);
    for (let k = 0; k < ranges.length; k++) {
      const keys = isErr(crit[k]) ? null : critKeys(crit[k]);
      if (!keys) continue;
      const m = lookIndex(ranges[k], 'flat', 0, 'all');
      let cand: number[] = [];
      for (const key of keys) { const l = m.get(key) as number[] | undefined; if (l) cand = cand.length ? [...new Set([...cand, ...l])].sort((x, y) => x - y) : l; }
      return ranges.length === 1 ? cand.slice() : cand.filter((i) => ranges.every((r, j) => j === k || tests[j](r[i])));
    }
  }
  const out: number[] = [];
  for (let i = 0; i < n; i++) if (ranges.every((r, k) => tests[k](r[i]))) out.push(i);
  return out;
};
const pickNums = (a: Arr, idx: number[]) => idx.map((i) => a[i]).filter((x): x is number => typeof x === 'number');
const roundTo = (x: number, d: number, mode: 'near' | 'up' | 'down') => {
  const f = 10 ** d;
  const y = Math.abs(x) * f;
  const r = mode === 'near' ? Math.round(+y.toFixed(9)) : mode === 'up' ? Math.ceil(+y.toFixed(9)) : Math.floor(+y.toFixed(9));
  return (Math.sign(x) * r) / f;
};
const mean = (n: number[]) => n.reduce((a, b) => a + b, 0) / n.length;
const variance = (n: number[], sample: boolean) => {
  if (n.length < (sample ? 2 : 1)) throw new FErr('#DIV/0!');
  const m = mean(n);
  return n.reduce((a, b) => a + (b - m) ** 2, 0) / (n.length - (sample ? 1 : 0));
};
const ymd = (s: number) => { const d = fromSerial(s); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()] as const; };
const addMonths = (s: number, k: number, eom: boolean) => {
  const [y, m, d] = ymd(s);
  const last = new Date(Date.UTC(y, m - 1 + k + 1, 0)).getUTCDate();
  return eom ? toSerial(y, m + k + 1, 0) : toSerial(y, m + k, Math.min(d, last));
};
const isWorkday = (s: number, hol: Set<number>) => { const w = fromSerial(s).getUTCDay(); return w !== 0 && w !== 6 && !hol.has(Math.floor(s)); };
const fvf = (r: number, n: number, pmt: number, pv: number, t: number) => (r === 0 ? -(pv + pmt * n) : -(pv * (1 + r) ** n + (pmt * (1 + r * t) * ((1 + r) ** n - 1)) / r));
const lookupApprox = (vals: (Val | ErrV)[], x: Val) => {
  // tìm giá trị lớn nhất ≤ x (vùng đã sắp xếp tăng dần)
  let best = -1;
  for (let i = 0; i < vals.length; i++) {
    const v = vals[i];
    if (v === '' || isErr(v)) continue;
    if (typeof v !== typeof x && !(typeof v === 'number' && typeof x === 'number')) continue;
    if (cmpV(v, x) <= 0) best = i; else break;
  }
  return best;
};
/* ---------- chỉ mục tra cứu ----------
   Vùng lớn được nhớ theo phiên bản sổ (mọi công thức dùng cùng vùng nhận cùng một mảng), nên VLOOKUP/MATCH/XLOOKUP
   chính xác và SUMIF/COUNTIF… điều kiện "bằng" dựng bảng băm của vùng một lần rồi tra trực tiếp: 20.000 VLOOKUP trên
   bảng 20.000 hàng từ ~200 triệu phép so sánh còn ~40.000 (như bộ nhớ đệm tra cứu của Excel). Khóa theo đúng phép so
   sánh eq/criteria: số và số → 'n…', chữ dạng số/ngày → 'm…' (khớp với số, không khớp chữ khác), chữ → 's…' (không phân biệt hoa thường), TRUE/FALSE → 'b…'. */
const numLike = (v: string): number | null => (v.trim() !== '' && !isNaN(Number(v)) ? Number(v) : parseDate(v));
const valKeys = (v: Val | ErrV): string[] => {
  if (isErr(v)) return [];
  if (typeof v === 'number') return ['n' + v];
  if (typeof v === 'boolean') return ['b' + v];
  if (v === '') return [];
  const n = numLike(v);
  return n === null ? ['s' + v.toLowerCase()] : ['s' + v.toLowerCase(), 'm' + n];
};
type IdxKind = 'first' | 'all';
const IDX = new WeakMap<object, Map<string, Map<string, number | number[]>>>();
/** bảng băm giá trị → vị trí đầu tiên ('first') hoặc mọi vị trí ('all') của một cột/hàng/toàn mảng */
function lookIndex(t: Arr, axis: 'col' | 'row' | 'flat', k: number, kind: IdxKind): Map<string, number | number[]> {
  let per = IDX.get(t);
  if (!per) { per = new Map(); IDX.set(t, per); }
  const id = kind + axis + k;
  let m = per.get(id);
  if (m) return m;
  m = new Map();
  const n = axis === 'col' ? t.rows : axis === 'row' ? t.cols : t.length;
  for (let i = 0; i < n; i++) {
    const v = axis === 'col' ? t[i * t.cols + k] : axis === 'row' ? t[k * t.cols + i] : t[i];
    for (const key of valKeys(v)) {
      if (kind === 'first') { if (!m.has(key)) m.set(key, i); }
      else { const l = m.get(key) as number[] | undefined; if (l) l.push(i); else m.set(key, [i]); }
    }
  }
  per.set(id, m);
  return m;
}
/** khóa cần tra cho giá trị tìm x (đúng ngữ nghĩa eq); null = phải dò tuần tự (ký tự đại diện, ô trống) */
const findKeys = (x: Val): string[] | null => {
  if (typeof x === 'number') return ['n' + x, 'm' + x];
  if (typeof x === 'boolean') return ['b' + x];
  if (x === '' || /[*?~]/.test(x)) return null;
  const n = numLike(x);
  return n === null ? ['s' + x.toLowerCase()] : ['s' + x.toLowerCase(), 'n' + n];
};
const IDX_MIN = 64;
const exactIdx = (vals: (Val | ErrV)[], x: Val, src?: { t: Arr; axis: 'col' | 'row' | 'flat'; k: number }) => {
  if (typeof x === 'string' && /[*?]/.test(x)) { const re = wild(x); return vals.findIndex((v) => typeof v === 'string' && re.test(v)); }
  const keys = vals.length >= IDX_MIN ? findKeys(x) : null;
  if (keys) {
    const m = lookIndex(src?.t ?? (vals as Arr), src?.axis ?? 'flat', src?.k ?? 0, 'first');
    let best = -1;
    for (const k of keys) { const i = m.get(k) as number | undefined; if (i !== undefined && (best < 0 || i < best)) best = i; }
    return best;
  }
  return vals.findIndex((v) => eq(v, x));
};
/** khóa cho điều kiện "bằng" của SUMIF/COUNTIF… (đúng ngữ nghĩa criteria); null = phải dò tuần tự */
const critKeys = (c: Val): string[] | null => {
  if (typeof c === 'number') return ['n' + c, 'm' + c];
  if (typeof c === 'boolean') return ['b' + c];
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(c)!;
  if ((m[1] ?? '=') !== '=' || m[2] === '' || /[*?~]/.test(m[2])) return null;
  const n = m[2].trim() !== '' && !isNaN(Number(m[2])) ? Number(m[2]) : parseDate(m[2]);
  if (n !== null) return ['n' + n, 'm' + n];
  const l = m[2].toLowerCase();
  return l === 'true' || l === 'false' ? ['s' + l, 'b' + l] : ['s' + l];
};
const VI_DOW = ['Chủ nhật', 'Thứ hai', 'Thứ ba', 'Thứ tư', 'Thứ năm', 'Thứ sáu', 'Thứ bảy'];
const VI_DOW_S = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];

type Fn = (a: Arg[]) => Val | Arr;
// vùng hàng trăm nghìn ô: không trải mảng thành tham số (tràn ngăn xếp)
export const maxOf = (n: number[]) => { let m = -Infinity; for (const x of n) if (x > m) m = x; return m; };
export const minOf = (n: number[]) => { let m = Infinity; for (const x of n) if (x < m) m = x; return m; };
/** Cộng có bù sai số làm tròn (Neumaier): tổng hàng chục nghìn số lẻ không lệch theo thứ tự cộng */
const sumOf = (n: number[]) => { let s = 0, c = 0; for (const x of n) { const t = s + x; if (Math.abs(s) >= Math.abs(x)) c += s - t + x; else c += x - t + s; s = t; } return Number.isFinite(c) ? s + c : s; };
const FN: Record<string, Fn> = {
  /* --- Toán, tổng hợp --- */
  SUM: (a) => sumOf(nums(a)),
  AVERAGE: (a) => { const n = nums(a); if (!n.length) throw new FErr('#DIV/0!'); return mean(n); },
  AVERAGEA: (a) => { const v = flat(a).filter((x) => x !== ''); if (!v.length) throw new FErr('#DIV/0!'); return mean(v.map((x) => (typeof x === 'number' ? x : x === true ? 1 : 0))); },
  MIN: (a) => { const n = nums(a); return n.length ? minOf(n) : 0; },
  MAX: (a) => { const n = nums(a); return n.length ? maxOf(n) : 0; },
  COUNT: (a) => flat(a).filter((x) => typeof x === 'number').length,
  COUNTA: (a) => flat(a).filter((x) => x !== '').length,
  COUNTBLANK: (a) => flat(a).filter((x) => x === '').length,
  PRODUCT: (a) => nums(a).reduce((x, y) => x * y, 1),
  SUMPRODUCT: (a) => {
    const arrs = a.map(arr);
    const n = arrs[0].length;
    if (arrs.some((x) => x.length !== n)) throw new FErr('#VALUE!');
    let s = 0;
    for (let i = 0; i < n; i++) s += arrs.reduce((p, x) => { const v = x[i]; if (isErr(v)) raise(v); return p * (typeof v === 'number' ? v : typeof v === 'boolean' ? +v : 0); }, 1);
    return s;
  },
  SUBTOTAL: (a) => {
    const k = num(a[0]) % 100, rest = a.slice(1);
    const f = ({ 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 7: 'STDEV.S', 8: 'STDEV.P', 9: 'SUM', 10: 'VAR.S', 11: 'VAR.P' } as Record<number, string>)[k];
    if (!f) throw new FErr('#VALUE!');
    return FN[f](rest);
  },
  ROUND: (a) => roundTo(num(a[0]), num(a[1]), 'near'),
  ROUNDUP: (a) => roundTo(num(a[0]), num(a[1]), 'up'),
  ROUNDDOWN: (a) => roundTo(num(a[0]), num(a[1]), 'down'),
  INT: (a) => Math.floor(num(a[0])),
  TRUNC: (a) => roundTo(num(a[0]), num(a[1]), 'down'),
  ABS: (a) => Math.abs(num(a[0])),
  SIGN: (a) => Math.sign(num(a[0])),
  MOD: (a) => { const n = num(a[0]), d = num(a[1]); if (d === 0) throw new FErr('#DIV/0!'); return n - d * Math.floor(n / d); },
  SQRT: (a) => { const n = num(a[0]); if (n < 0) throw new FErr('#NUM!'); return Math.sqrt(n); },
  POWER: (a) => num(a[0]) ** num(a[1]),
  EXP: (a) => Math.exp(num(a[0])),
  LN: (a) => { const n = num(a[0]); if (n <= 0) throw new FErr('#NUM!'); return Math.log(n); },
  LOG: (a) => { const n = num(a[0]); if (n <= 0) throw new FErr('#NUM!'); return Math.log(n) / Math.log(a[1] === undefined ? 10 : num(a[1])); },
  LOG10: (a) => Math.log10(num(a[0])),
  PI: () => Math.PI,
  CEILING: (a) => { const x = num(a[0]), s = a[1] === undefined ? 1 : num(a[1]); return s === 0 ? 0 : Math.ceil(+(x / s).toFixed(9)) * s; },
  FLOOR: (a) => { const x = num(a[0]), s = a[1] === undefined ? 1 : num(a[1]); if (s === 0) throw new FErr('#DIV/0!'); return Math.floor(+(x / s).toFixed(9)) * s; },
  MROUND: (a) => { const x = num(a[0]), s = num(a[1]); return s === 0 ? 0 : Math.round(+(x / s).toFixed(9)) * s; },
  RAND: () => Math.random(),
  RANDBETWEEN: (a) => { const lo = Math.ceil(num(a[0])), hi = Math.floor(num(a[1])); return lo + Math.floor(Math.random() * (hi - lo + 1)); },
  /* --- Thống kê --- */
  LARGE: (a) => { const n = nums([a[0]]).sort((x, y) => y - x), k = num(a[1]); if (k < 1 || k > n.length) throw new FErr('#NUM!'); return n[k - 1]; },
  SMALL: (a) => { const n = nums([a[0]]).sort((x, y) => x - y), k = num(a[1]); if (k < 1 || k > n.length) throw new FErr('#NUM!'); return n[k - 1]; },
  MEDIAN: (a) => { const n = nums(a).sort((x, y) => x - y); if (!n.length) throw new FErr('#NUM!'); const m = n.length >> 1; return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2; },
  'MODE.SNGL': (a) => { const n = nums(a); const c = new Map<number, number>(); n.forEach((x) => c.set(x, (c.get(x) ?? 0) + 1)); let best = NaN, k = 1; c.forEach((v, x) => { if (v > k) { k = v; best = x; } }); if (isNaN(best)) throw new FErr('#N/A'); return best; },
  'RANK.EQ': (a) => { const x = num(a[0]), n = nums([a[1]]), desc = !a[2] || num(a[2]) === 0; if (!n.includes(x)) throw new FErr('#N/A'); return 1 + n.filter((v) => (desc ? v > x : v < x)).length; },
  'STDEV.S': (a) => Math.sqrt(variance(nums(a), true)),
  'STDEV.P': (a) => Math.sqrt(variance(nums(a), false)),
  'VAR.S': (a) => variance(nums(a), true),
  'VAR.P': (a) => variance(nums(a), false),
  'PERCENTILE.INC': (a) => { const n = nums([a[0]]).sort((x, y) => x - y), k = num(a[1]); if (!n.length || k < 0 || k > 1) throw new FErr('#NUM!'); const h = (n.length - 1) * k, lo = Math.floor(h); return n[lo] + (h - lo) * ((n[lo + 1] ?? n[lo]) - n[lo]); },
  'QUARTILE.INC': (a) => FN['PERCENTILE.INC']([a[0], num(a[1]) / 4]),
  CORREL: (a) => { const x = arr(a[0]), y = arr(a[1]); const p: [number, number][] = []; x.forEach((v, i) => { if (typeof v === 'number' && typeof y[i] === 'number') p.push([v, y[i] as number]); }); const mx = mean(p.map((q) => q[0])), my = mean(p.map((q) => q[1])); let sxy = 0, sx = 0, sy = 0; p.forEach(([u, v]) => { sxy += (u - mx) * (v - my); sx += (u - mx) ** 2; sy += (v - my) ** 2; }); if (!sx || !sy) throw new FErr('#DIV/0!'); return sxy / Math.sqrt(sx * sy); },
  /* --- Có điều kiện --- */
  SUMIF: (a) => { const idx = matchIdx([a[0], a[1]]); return pickNums(arr(a[2] ?? a[0]), idx).reduce((x, y) => x + y, 0); },
  SUMIFS: (a) => pickNums(arr(a[0]), matchIdx(a.slice(1))).reduce((x, y) => x + y, 0),
  COUNTIF: (a) => matchIdx([a[0], a[1]]).length,
  COUNTIFS: (a) => matchIdx(a).length,
  AVERAGEIF: (a) => { const n = pickNums(arr(a[2] ?? a[0]), matchIdx([a[0], a[1]])); if (!n.length) throw new FErr('#DIV/0!'); return mean(n); },
  AVERAGEIFS: (a) => { const n = pickNums(arr(a[0]), matchIdx(a.slice(1))); if (!n.length) throw new FErr('#DIV/0!'); return mean(n); },
  MAXIFS: (a) => { const n = pickNums(arr(a[0]), matchIdx(a.slice(1))); return n.length ? maxOf(n) : 0; },
  MINIFS: (a) => { const n = pickNums(arr(a[0]), matchIdx(a.slice(1))); return n.length ? minOf(n) : 0; },
  /* --- Logic --- */
  IF: (a) => { const v = truthy(a[0]) ? a[1] ?? true : a[2] ?? false; return v as Val; },
  IFS: (a) => { for (let i = 0; i + 1 < a.length; i += 2) if (truthy(a[i])) return a[i + 1] as Val; throw new FErr('#N/A'); },
  SWITCH: (a) => { const x = a[0] as Val; for (let i = 1; i + 1 < a.length; i += 2) if (eq(x, a[i] as Val)) return a[i + 1] as Val; if ((a.length - 1) % 2) return a[a.length - 1] as Val; throw new FErr('#N/A'); },
  IFERROR: (a) => (isErr(a[0]) ? a[1] ?? '' : a[0]) as Val,
  IFNA: (a) => (isErr(a[0]) && a[0].e === '#N/A' ? a[1] ?? '' : a[0]) as Val,
  AND: (a) => flat(a).filter((x) => x !== '').every((x) => truthy(x)),
  OR: (a) => flat(a).filter((x) => x !== '').some((x) => truthy(x)),
  XOR: (a) => flat(a).filter((x) => x !== '' && truthy(x)).length % 2 === 1,
  NOT: (a) => !truthy(a[0]),
  TRUE: () => true,
  FALSE: () => false,
  /* --- Thông tin --- */
  ISBLANK: (a) => a[0] === '' || (isArr(a[0]) && a[0][0] === ''),
  ISNUMBER: (a) => typeof (isArr(a[0]) ? a[0][0] : a[0]) === 'number',
  ISTEXT: (a) => { const v = isArr(a[0]) ? a[0][0] : a[0]; return typeof v === 'string' && v !== ''; },
  ISLOGICAL: (a) => typeof a[0] === 'boolean',
  ISERROR: (a) => isErr(a[0]),
  'ERROR.TYPE': (a) => { const i = isErr(a[0]) ? ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'].indexOf(a[0].e) : -1; if (i < 0) throw new FErr('#N/A'); return i + 1; },
  ISERR: (a) => isErr(a[0]) && a[0].e !== '#N/A',
  ISNA: (a) => isErr(a[0]) && a[0].e === '#N/A',
  NA: () => { throw new FErr('#N/A'); },
  /* --- Văn bản --- */
  CONCAT: (a) => flat(a).map((x) => str(x)).join(''),
  CONCATENATE: (a) => a.map((x) => str(x)).join(''),
  TEXTJOIN: (a) => { const d = str(a[0]), skip = truthy(a[1]); return flat(a.slice(2)).map((x) => str(x)).filter((x) => !skip || x !== '').join(d); },
  LEFT: (a) => str(a[0]).slice(0, a[1] === undefined ? 1 : num(a[1])),
  RIGHT: (a) => { const s = str(a[0]), n = a[1] === undefined ? 1 : num(a[1]); return n ? s.slice(-n) : ''; },
  MID: (a) => { const s = str(a[0]), st = num(a[1]); if (st < 1) throw new FErr('#VALUE!'); return s.substr(st - 1, num(a[2])); },
  LEN: (a) => str(a[0]).length,
  TRIM: (a) => str(a[0]).trim().replace(/ {2,}/g, ' '),
  CLEAN: (a) => str(a[0]).replace(/[\u0000-\u001f]/g, ''),
  UPPER: (a) => str(a[0]).toLocaleUpperCase('vi'),
  LOWER: (a) => str(a[0]).toLocaleLowerCase('vi'),
  PROPER: (a) => str(a[0]).toLocaleLowerCase('vi').replace(/(^|[^\p{L}])(\p{L})/gu, (_, p: string, c: string) => p + c.toLocaleUpperCase('vi')),
  // mã định dạng trong TEXT theo Excel tiếng Việt: "." là phân cách hàng nghìn, "," là dấu thập phân (TEXT(x;"#.##0,0")) – tệp lập ở Excel tiếng Việt
  TEXT: (a) => { const v = a[0]; const code = viCode(str(a[1])); if (typeof v === 'string' && isNaN(Number(v)) && parseDate(v) === null) return v; return formatCode(num(v), code); },
  VALUE: (a) => valueOf(a[0]),
  SUBSTITUTE: (a) => {
    const s = str(a[0]), o = str(a[1]), n = str(a[2]);
    if (!o) return s;
    if (a[3] === undefined) return s.split(o).join(n);
    const k = num(a[3]); let i = -1;
    for (let j = 0; j < k; j++) { i = s.indexOf(o, i + 1); if (i < 0) return s; }
    return s.slice(0, i) + n + s.slice(i + o.length);
  },
  REPLACE: (a) => { const s = str(a[0]), st = num(a[1]) - 1, n = num(a[2]); return s.slice(0, st) + str(a[3]) + s.slice(st + n); },
  FIND: (a) => { const i = str(a[1]).indexOf(str(a[0]), (a[2] === undefined ? 1 : num(a[2])) - 1); if (i < 0) throw new FErr('#VALUE!'); return i + 1; },
  SEARCH: (a) => { const i = str(a[1]).toLocaleLowerCase('vi').indexOf(str(a[0]).toLocaleLowerCase('vi'), (a[2] === undefined ? 1 : num(a[2])) - 1); if (i < 0) throw new FErr('#VALUE!'); return i + 1; },
  REPT: (a) => str(a[0]).repeat(Math.max(0, num(a[1]))),
  EXACT: (a) => str(a[0]) === str(a[1]),
  CHAR: (a) => String.fromCharCode(num(a[0])),
  CODE: (a) => str(a[0]).charCodeAt(0),
  /* --- Ngày giờ --- */
  TODAY: () => { const d = new Date(); return toSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()); },
  NOW: () => { const d = new Date(); return toSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; },
  DATE: (a) => toSerial(num(a[0]), num(a[1]), num(a[2])),
  TIME: (a) => (num(a[0]) * 3600 + num(a[1]) * 60 + num(a[2])) / 86400,
  YEAR: (a) => ymd(num(a[0]))[0],
  MONTH: (a) => ymd(num(a[0]))[1],
  DAY: (a) => ymd(num(a[0]))[2],
  HOUR: (a) => Math.floor(((num(a[0]) % 1) * 24) + 1e-9),
  MINUTE: (a) => Math.floor(((num(a[0]) * 1440) % 60) + 1e-7),
  WEEKDAY: (a) => { const w = fromSerial(num(a[0])).getUTCDay(), t = a[1] === undefined ? 1 : num(a[1]); return t === 2 ? (w + 6) % 7 + 1 : t === 3 ? (w + 6) % 7 : w + 1; },
  WEEKNUM: (a) => { const s = num(a[0]), [y] = ymd(s), j1 = toSerial(y, 1, 1), t = a[1] === undefined ? 1 : num(a[1]); const off = t === 2 ? (fromSerial(j1).getUTCDay() + 6) % 7 : fromSerial(j1).getUTCDay(); return Math.floor((s - j1 + off) / 7) + 1; },
  EDATE: (a) => addMonths(num(a[0]), Math.trunc(num(a[1])), false),
  EOMONTH: (a) => addMonths(num(a[0]), Math.trunc(num(a[1])), true),
  DAYS: (a) => Math.floor(num(a[0])) - Math.floor(num(a[1])),
  NETWORKDAYS: (a) => {
    let s = Math.floor(num(a[0])), e = Math.floor(num(a[1])), sign = 1;
    if (e < s) { [s, e] = [e, s]; sign = -1; }
    const hol = new Set(a[2] === undefined ? [] : nums([a[2]]).map(Math.floor));
    let n = 0;
    for (let d = s; d <= e; d++) if (isWorkday(d, hol)) n++;
    return n * sign;
  },
  WORKDAY: (a) => {
    let d = Math.floor(num(a[0])), k = Math.trunc(num(a[1]));
    const hol = new Set(a[2] === undefined ? [] : nums([a[2]]).map(Math.floor));
    const st = k >= 0 ? 1 : -1;
    while (k !== 0) { d += st; if (isWorkday(d, hol)) k -= st; }
    return d;
  },
  DATEDIF: (a) => {
    const s = Math.floor(num(a[0])), e = Math.floor(num(a[1])), u = str(a[2]).toUpperCase();
    if (e < s) throw new FErr('#NUM!');
    const [y1, m1, d1] = ymd(s), [y2, m2, d2] = ymd(e);
    let months = (y2 - y1) * 12 + (m2 - m1); if (d2 < d1) months--;
    if (u === 'Y') return Math.floor(months / 12);
    if (u === 'M') return months;
    if (u === 'D') return e - s;
    if (u === 'YM') return months % 12;
    if (u === 'MD') return d2 >= d1 ? d2 - d1 : e - toSerial(y2, m2 - 1, d1);
    if (u === 'YD') { let x = toSerial(y2, m1, d1); if (x > e) x = toSerial(y2 - 1, m1, d1); return e - x; }
    throw new FErr('#NUM!');
  },
  /* --- Tra cứu, tham chiếu --- */
  VLOOKUP: (a) => {
    const x = (isArr(a[0]) ? a[0][0] : a[0]) as Val, t = arr(a[1]), c = num(a[2]), approx = a[3] === undefined ? true : truthy(a[3]);
    if (c < 1 || c > t.cols) throw new FErr('#REF!');
    let i: number;
    if (approx) i = lookupApprox(Array.from({ length: t.rows }, (_, r) => at(t, r, 0)), x);
    else if (t.rows >= IDX_MIN && findKeys(x)) i = exactIdx({ length: t.rows } as unknown as (Val | ErrV)[], x, { t, axis: 'col', k: 0 });
    else i = exactIdx(Array.from({ length: t.rows }, (_, r) => at(t, r, 0)), x);
    if (i < 0) throw new FErr('#N/A');
    return at(t, i, c - 1) as Val;
  },
  HLOOKUP: (a) => {
    const x = (isArr(a[0]) ? a[0][0] : a[0]) as Val, t = arr(a[1]), r = num(a[2]), approx = a[3] === undefined ? true : truthy(a[3]);
    if (r < 1 || r > t.rows) throw new FErr('#REF!');
    let i: number;
    if (approx) i = lookupApprox(Array.from({ length: t.cols }, (_, c) => at(t, 0, c)), x);
    else if (t.cols >= IDX_MIN && findKeys(x)) i = exactIdx({ length: t.cols } as unknown as (Val | ErrV)[], x, { t, axis: 'row', k: 0 });
    else i = exactIdx(Array.from({ length: t.cols }, (_, c) => at(t, 0, c)), x);
    if (i < 0) throw new FErr('#N/A');
    return at(t, r - 1, i) as Val;
  },
  MATCH: (a) => {
    const x = (isArr(a[0]) ? a[0][0] : a[0]) as Val, t = arr(a[1]), type = a[2] === undefined ? 1 : num(a[2]);
    const v: (Val | ErrV)[] = t;
    let i = -1;
    if (type === 0) i = exactIdx(v, x, { t, axis: 'flat', k: 0 });
    else if (type > 0) i = lookupApprox(v, x);
    else { for (let k = 0; k < v.length; k++) { if (v[k] === '') continue; if (cmpV(v[k], x) >= 0) i = k; else break; } }
    if (i < 0) throw new FErr('#N/A');
    return i + 1;
  },
  XMATCH: (a) => {
    const x = (isArr(a[0]) ? a[0][0] : a[0]) as Val, t = arr(a[1]), v: (Val | ErrV)[] = t, mode = a[2] === undefined ? 0 : num(a[2]);
    let i = exactIdx(v, x, { t, axis: 'flat', k: 0 });
    if (i < 0 && mode !== 0) {
      let best = -1;
      v.forEach((y, k) => { if (y === '' || isErr(y)) return; const d = cmpV(y, x); if ((mode < 0 && d < 0 && (best < 0 || cmpV(y, v[best]) > 0)) || (mode > 0 && d > 0 && (best < 0 || cmpV(y, v[best]) < 0))) best = k; });
      i = best;
    }
    if (i < 0) throw new FErr('#N/A');
    return i + 1;
  },
  XLOOKUP: (a) => {
    const x = (isArr(a[0]) ? a[0][0] : a[0]) as Val, look = arr(a[1]), ret = arr(a[2]);
    let i: number;
    try { i = (FN.XMATCH([x, look, a[4] ?? 0]) as number) - 1; } catch {
      if (a[3] !== undefined) return a[3] as Val;
      throw new FErr('#N/A');
    }
    const vertical = look.cols === 1;
    return (vertical ? at(ret, i, 0) : at(ret, 0, i)) as Val;
  },
  LOOKUP: (a) => {
    const x = (isArr(a[0]) ? a[0][0] : a[0]) as Val, t = arr(a[1]), wide = t.cols > t.rows;
    // dạng mảng: tìm ở hàng/cột đầu, trả hàng/cột cuối
    const keys = a[2] !== undefined || t.rows === 1 || t.cols === 1 ? t : wide ? t.slice(0, t.cols) : Array.from({ length: t.rows }, (_, r) => at(t, r, 0));
    const i = lookupApprox(keys, x); if (i < 0) throw new FErr('#N/A');
    const v = a[2] !== undefined ? arr(a[2])[i] : keys === t ? t[i] : wide ? at(t, t.rows - 1, i) : at(t, i, t.cols - 1);
    if (v === undefined) throw new FErr('#REF!'); if (isErr(v)) raise(v);
    return v as Val;
  },
  TRANSPOSE: (a) => { const t = arr(a[0]), o: (Val | ErrV)[] = []; for (let c = 0; c < t.cols; c++) for (let r = 0; r < t.rows; r++) o.push(at(t, r, c)); return mkArr(o, t.cols, t.rows) as unknown as Val; },
  MMULT: (a) => {
    const x = arr(a[0]), y = arr(a[1]); if (x.cols !== y.rows) throw new FErr('#VALUE!');
    const n = (v: Val | ErrV): number => { if (isErr(v)) raise(v); if (typeof v !== 'number') throw new FErr('#VALUE!'); return v; }, o: number[] = [];
    for (let r = 0; r < x.rows; r++) for (let c = 0; c < y.cols; c++) { let s = 0; for (let k = 0; k < x.cols; k++) s += n(at(x, r, k)) * n(at(y, k, c)); o.push(s); }
    return mkArr(o, x.rows, y.cols) as unknown as Val;
  },
  FREQUENCY: (a) => { const n = nums([a[0]]), b = nums([a[1]]), o = Array<number>(b.length + 1).fill(0), s = b.map((v, i) => [v, i]).sort((p, q) => p[0] - q[0]); for (const v of n) { const k = s.find((p) => v <= p[0]); o[k ? k[1] : b.length]++; } return mkArr(o, o.length, 1) as unknown as Val; },
  INDEX: (a) => {
    const t = arr(a[0]);
    let r = num(a[1]), c = a[2] === undefined ? 0 : num(a[2]);
    if (t.rows === 1 && a[2] === undefined) { c = r; r = 1; }
    if (t.cols === 1 && !c) c = 1;
    if (r < 0 || c < 0 || r > t.rows || c > t.cols) throw new FErr('#REF!');
    r = Math.trunc(r); c = Math.trunc(c);
    // hàng 0 hoặc cột 0: cả cột, cả hàng (SUM(INDEX(vùng;0;MATCH(…))))
    if (!r || !c) {
      const ra = r ? r - 1 : 0, rb = r ? r : t.rows, ca = c ? c - 1 : 0, cb = c ? c : t.cols, out: (Val | ErrV)[] = [];
      for (let i = ra; i < rb; i++) for (let j = ca; j < cb; j++) out.push(at(t, i, j));
      const res = mkArr(out, rb - ra, cb - ca); if (t.origin) res.origin = [t.origin[0] + ra, t.origin[1] + ca];
      return res as unknown as Val;
    }
    const v = at(t, r - 1, c - 1);
    if (isErr(v)) raise(v);
    return v as Val;
  },
  CHOOSE: (a) => { const i = num(a[0]); if (i < 1 || i >= a.length) throw new FErr('#VALUE!'); return a[i] as Val; },
  ROWS: (a) => arr(a[0]).rows,
  COLUMNS: (a) => arr(a[0]).cols,
  /* --- Tài chính --- */
  PMT: (a) => { const r = num(a[0]), n = num(a[1]), pv = num(a[2]), fv = num(a[3]), t = num(a[4]); if (r === 0) return -(pv + fv) / n; return -(r * (fv + pv * (1 + r) ** n)) / ((1 + r * t) * ((1 + r) ** n - 1)); },
  PV: (a) => { const r = num(a[0]), n = num(a[1]), pmt = num(a[2]), fv = num(a[3]), t = num(a[4]); if (r === 0) return -(fv + pmt * n); return -(fv + (pmt * (1 + r * t) * ((1 + r) ** n - 1)) / r) / (1 + r) ** n; },
  FV: (a) => fvf(num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4])),
  NPER: (a) => { const r = num(a[0]), pmt = num(a[1]), pv = num(a[2]), fv = num(a[3]), t = num(a[4]); if (r === 0) return -(pv + fv) / pmt; const z = pmt * (1 + r * t); const v = (z - fv * r) / (z + pv * r); if (v <= 0) throw new FErr('#NUM!'); return Math.log(v) / Math.log(1 + r); },
  RATE: (a) => {
    const n = num(a[0]), pmt = num(a[1]), pv = num(a[2]), fv = num(a[3]), t = num(a[4]);
    let r = a[5] === undefined ? 0.1 : num(a[5]);
    const f = (x: number) => -fvf(x, n, pmt, pv, t) - fv;
    for (let k = 0; k < 100; k++) {
      const y = f(r), h = 1e-6, d = (f(r + h) - y) / h;
      if (!isFinite(d) || d === 0) break;
      const nr = r - (y - 0) / d;
      if (Math.abs(nr - r) < 1e-10) return nr;
      r = nr;
    }
    if (Math.abs(f(r)) < 1e-6) return r;
    throw new FErr('#NUM!');
  },
  NPV: (a) => { const r = num(a[0]); return nums(a.slice(1)).reduce((s, v, i) => s + v / (1 + r) ** (i + 1), 0); },
  IRR: (a) => {
    const v = nums([a[0]]);
    if (!v.some((x) => x > 0) || !v.some((x) => x < 0)) throw new FErr('#NUM!');
    const npv = (r: number) => v.reduce((s, x, i) => s + x / (1 + r) ** i, 0);
    let r = a[1] === undefined ? 0.1 : num(a[1]);
    for (let k = 0; k < 100; k++) {
      const y = npv(r), d = (npv(r + 1e-6) - y) / 1e-6;
      if (!d) break;
      const nr = r - y / d;
      if (Math.abs(nr - r) < 1e-10) return nr;
      r = nr;
    }
    let lo = -0.99, hi = 10;
    for (let k = 0; k < 200; k++) { const m = (lo + hi) / 2; if (npv(lo) * npv(m) <= 0) hi = m; else lo = m; }
    return (lo + hi) / 2;
  },
};
// tên cũ, tên tương thích
FN.RANK = FN['RANK.EQ']; FN.STDEV = FN['STDEV.S']; FN.STDEVP = FN['STDEV.P']; FN.VAR = FN['VAR.S']; FN.VARP = FN['VAR.P'];
FN.MODE = FN['MODE.SNGL']; FN.PERCENTILE = FN['PERCENTILE.INC']; FN.QUARTILE = FN['QUARTILE.INC'];
Object.assign(FN, moreFns({ num, nums, str, flat, fail: (e) => { throw new FErr(e); }, parseDate, ymd, toSerial }));
FN['FORECAST.LINEAR'] = FN.FORECAST; FN['PERCENTRANK.INC'] = FN.PERCENTRANK;
/** Tham số nhận MỘT giá trị: gặp vùng, mảng thì tính cho từng phần tử như Excel – SUMPRODUCT((MONTH(A2:A9)=3)*B2:B9), MAX(IF(A2:A9>5;B2:B9)) */
const EACH = new Set(('ABS CEILING CHAR CLEAN CODE DATE DATEDIF DAY DAYS DAYS360 EDATE EOMONTH EXACT EXP FIND FLOOR HOUR INT ISBLANK ISERR ISERROR ISLOGICAL ISNA ISNUMBER ISTEXT ISNONTEXT LEFT LEN LN LOG LOG10 LOWER MID MINUTE MOD MONTH MROUND NOT POWER PROPER '
  + 'REPLACE REPT RIGHT ROUND ROUNDDOWN ROUNDUP SEARCH SECOND SIGN SQRT SUBSTITUTE TEXT TIME TRIM TRUNC UPPER VALUE WEEKDAY WEEKNUM ISOWEEKNUM YEAR SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH DEGREES RADIANS EVEN ODD FACT COMBIN QUOTIENT ISEVEN ISODD '
  + 'CEILING.MATH FLOOR.MATH UNICHAR UNICODE DATEVALUE TIMEVALUE YEARFRAC IF IFERROR IFNA IFS SWITCH CHOOSE').split(' '));
const odd = (i: number) => i % 2 === 1, even2 = (i: number) => i >= 2 && i % 2 === 0;
const EACH_AT: Record<string, (i: number) => boolean> = {
  COUNTIF: odd, SUMIF: (i) => i === 1, AVERAGEIF: (i) => i === 1, COUNTIFS: odd, SUMIFS: even2, AVERAGEIFS: even2, MAXIFS: even2, MINIFS: even2,
  VLOOKUP: (i) => i !== 1, HLOOKUP: (i) => i !== 1, MATCH: (i) => i !== 1, XMATCH: (i) => i !== 1, XLOOKUP: (i) => i === 0, LOOKUP: (i) => i === 0, LARGE: (i) => i === 1, SMALL: (i) => i === 1, 'RANK.EQ': (i) => i === 0, RANK: (i) => i === 0, INDEX: (i) => i > 0,
};
const eachAt = (f: string): ((i: number) => boolean) | undefined => (EACH.has(f) ? () => true : EACH_AT[f]);
/** chỉ tham số đầu quyết định có tính từng phần tử không; các nhánh là vùng thì trả nguyên vùng */
const BY_FIRST = new Set(['IF', 'IFERROR', 'IFNA', 'CHOOSE']);
/** Hàm được nhận tham số lỗi mà không tự báo lỗi ngay */
const LAZY = new Set(['ERROR.TYPE', 'IF', 'IFS', 'SWITCH', 'CHOOSE', 'IFERROR', 'IFNA', 'ISERROR', 'ISERR', 'ISNA', 'ISBLANK', 'ISNUMBER', 'ISTEXT', 'ISLOGICAL']);

/** Danh mục hàm cho hộp thoại Chèn hàm và menu Thư viện hàm: [tên, nhóm, cú pháp, mô tả] */
export const FN_CATS = ['Tài chính', 'Logic', 'Văn bản', 'Ngày giờ', 'Tra cứu', 'Toán', 'Thống kê', 'Thông tin'] as const;
export const FN_CATALOG: [string, (typeof FN_CATS)[number], string, string][] = [
  ['PMT', 'Tài chính', 'PMT(lãi_suất, số_kỳ, hiện_giá, [giá_trị_cuối], [kiểu])', 'Số tiền trả góp mỗi kỳ'],
  ['PV', 'Tài chính', 'PV(lãi_suất, số_kỳ, trả_mỗi_kỳ, [giá_trị_cuối], [kiểu])', 'Giá trị hiện tại của khoản đầu tư'],
  ['FV', 'Tài chính', 'FV(lãi_suất, số_kỳ, trả_mỗi_kỳ, [hiện_giá], [kiểu])', 'Giá trị tương lai của khoản đầu tư'],
  ['NPV', 'Tài chính', 'NPV(lãi_suất, dòng_tiền1, …)', 'Giá trị hiện tại ròng'],
  ['IRR', 'Tài chính', 'IRR(dòng_tiền, [ước_đoán])', 'Tỷ suất hoàn vốn nội bộ'],
  ['RATE', 'Tài chính', 'RATE(số_kỳ, trả_mỗi_kỳ, hiện_giá, [giá_trị_cuối])', 'Lãi suất mỗi kỳ'],
  ['NPER', 'Tài chính', 'NPER(lãi_suất, trả_mỗi_kỳ, hiện_giá, [giá_trị_cuối])', 'Số kỳ thanh toán'],
  ['IF', 'Logic', 'IF(điều_kiện, giá_trị_nếu_đúng, [giá_trị_nếu_sai])', 'Chọn giá trị theo điều kiện'],
  ['IFS', 'Logic', 'IFS(đk1, giá_trị1, đk2, giá_trị2, …)', 'Nhiều điều kiện, lấy điều kiện đúng đầu tiên'],
  ['IFERROR', 'Logic', 'IFERROR(giá_trị, giá_trị_nếu_lỗi)', 'Thay kết quả lỗi bằng giá trị khác'],
  ['IFNA', 'Logic', 'IFNA(giá_trị, giá_trị_nếu_#N/A)', 'Thay lỗi #N/A bằng giá trị khác'],
  ['AND', 'Logic', 'AND(đk1, đk2, …)', 'Đúng khi mọi điều kiện đúng'],
  ['OR', 'Logic', 'OR(đk1, đk2, …)', 'Đúng khi có ít nhất một điều kiện đúng'],
  ['NOT', 'Logic', 'NOT(điều_kiện)', 'Đảo đúng/sai'],
  ['XOR', 'Logic', 'XOR(đk1, đk2, …)', 'Đúng khi số điều kiện đúng là số lẻ'],
  ['SWITCH', 'Logic', 'SWITCH(biểu_thức, giá_trị1, kết_quả1, …, [mặc_định])', 'Chọn kết quả theo giá trị khớp'],
  ['LEFT', 'Văn bản', 'LEFT(chuỗi, [số_ký_tự])', 'Lấy ký tự bên trái'],
  ['RIGHT', 'Văn bản', 'RIGHT(chuỗi, [số_ký_tự])', 'Lấy ký tự bên phải'],
  ['MID', 'Văn bản', 'MID(chuỗi, vị_trí, số_ký_tự)', 'Lấy ký tự ở giữa'],
  ['LEN', 'Văn bản', 'LEN(chuỗi)', 'Độ dài chuỗi'],
  ['TRIM', 'Văn bản', 'TRIM(chuỗi)', 'Bỏ khoảng trắng thừa'],
  ['CLEAN', 'Văn bản', 'CLEAN(chuỗi)', 'Bỏ ký tự điều khiển không in được'],
  ['CONCAT', 'Văn bản', 'CONCAT(chuỗi1, …)', 'Nối chuỗi'],
  ['TEXTJOIN', 'Văn bản', 'TEXTJOIN(dấu_nối, bỏ_ô_trống, chuỗi1, …)', 'Nối chuỗi có dấu phân cách'],
  ['TEXT', 'Văn bản', 'TEXT(giá_trị, "mã_định_dạng")', 'Đổi số/ngày thành chuỗi theo định dạng'],
  ['VALUE', 'Văn bản', 'VALUE(chuỗi)', 'Đổi chuỗi thành số'],
  ['SUBSTITUTE', 'Văn bản', 'SUBSTITUTE(chuỗi, cũ, mới, [lần_thứ])', 'Thay chuỗi con'],
  ['REPLACE', 'Văn bản', 'REPLACE(chuỗi, vị_trí, số_ký_tự, chuỗi_mới)', 'Thay theo vị trí'],
  ['FIND', 'Văn bản', 'FIND(tìm, trong_chuỗi, [bắt_đầu])', 'Vị trí chuỗi con (phân biệt hoa thường)'],
  ['SEARCH', 'Văn bản', 'SEARCH(tìm, trong_chuỗi, [bắt_đầu])', 'Vị trí chuỗi con (không phân biệt hoa thường)'],
  ['UPPER', 'Văn bản', 'UPPER(chuỗi)', 'Chữ hoa'],
  ['LOWER', 'Văn bản', 'LOWER(chuỗi)', 'Chữ thường'],
  ['PROPER', 'Văn bản', 'PROPER(chuỗi)', 'Viết Hoa Đầu Mỗi Từ'],
  ['REPT', 'Văn bản', 'REPT(chuỗi, số_lần)', 'Lặp chuỗi'],
  ['EXACT', 'Văn bản', 'EXACT(chuỗi1, chuỗi2)', 'So sánh hai chuỗi chính xác'],
  ['TODAY', 'Ngày giờ', 'TODAY()', 'Ngày hôm nay'],
  ['NOW', 'Ngày giờ', 'NOW()', 'Ngày giờ hiện tại'],
  ['DATE', 'Ngày giờ', 'DATE(năm, tháng, ngày)', 'Tạo ngày'],
  ['YEAR', 'Ngày giờ', 'YEAR(ngày)', 'Năm của ngày'],
  ['MONTH', 'Ngày giờ', 'MONTH(ngày)', 'Tháng của ngày'],
  ['DAY', 'Ngày giờ', 'DAY(ngày)', 'Ngày trong tháng'],
  ['WEEKDAY', 'Ngày giờ', 'WEEKDAY(ngày, [kiểu])', 'Thứ trong tuần (1 = Chủ nhật)'],
  ['WEEKNUM', 'Ngày giờ', 'WEEKNUM(ngày, [kiểu])', 'Số thứ tự tuần trong năm'],
  ['EDATE', 'Ngày giờ', 'EDATE(ngày, số_tháng)', 'Ngày sau/trước N tháng'],
  ['EOMONTH', 'Ngày giờ', 'EOMONTH(ngày, số_tháng)', 'Ngày cuối tháng'],
  ['NETWORKDAYS', 'Ngày giờ', 'NETWORKDAYS(từ_ngày, đến_ngày, [ngày_lễ])', 'Số ngày làm việc (trừ T7, CN, ngày lễ)'],
  ['WORKDAY', 'Ngày giờ', 'WORKDAY(từ_ngày, số_ngày, [ngày_lễ])', 'Ngày làm việc sau N ngày'],
  ['DATEDIF', 'Ngày giờ', 'DATEDIF(từ_ngày, đến_ngày, "Y|M|D|YM|MD|YD")', 'Khoảng cách năm/tháng/ngày (tính tuổi, thâm niên)'],
  ['DAYS', 'Ngày giờ', 'DAYS(đến_ngày, từ_ngày)', 'Số ngày giữa hai ngày'],
  ['TIME', 'Ngày giờ', 'TIME(giờ, phút, giây)', 'Tạo thời gian'],
  ['HOUR', 'Ngày giờ', 'HOUR(thời_gian)', 'Giờ'],
  ['MINUTE', 'Ngày giờ', 'MINUTE(thời_gian)', 'Phút'],
  ['VLOOKUP', 'Tra cứu', 'VLOOKUP(giá_trị, bảng, cột_thứ, [gần_đúng])', 'Tìm theo cột đầu, trả về cột chỉ định'],
  ['HLOOKUP', 'Tra cứu', 'HLOOKUP(giá_trị, bảng, hàng_thứ, [gần_đúng])', 'Tìm theo hàng đầu, trả về hàng chỉ định'],
  ['XLOOKUP', 'Tra cứu', 'XLOOKUP(giá_trị, vùng_tìm, vùng_trả_về, [nếu_không_thấy], [kiểu_khớp])', 'Tìm kiếm linh hoạt mọi hướng'],
  ['INDEX', 'Tra cứu', 'INDEX(vùng, hàng, [cột])', 'Giá trị tại hàng, cột'],
  ['MATCH', 'Tra cứu', 'MATCH(giá_trị, vùng, [kiểu_khớp])', 'Vị trí của giá trị trong vùng'],
  ['XMATCH', 'Tra cứu', 'XMATCH(giá_trị, vùng, [kiểu_khớp])', 'Vị trí (mặc định khớp chính xác)'],
  ['LOOKUP', 'Tra cứu', 'LOOKUP(giá_trị, vùng_tìm, [vùng_trả_về])', 'Tìm giá trị lớn nhất không vượt giá_trị (vùng tìm sắp tăng dần)'],
  ['TRANSPOSE', 'Tra cứu', 'TRANSPOSE(vùng)', 'Đổi hàng thành cột'],
  ['MMULT', 'Toán', 'MMULT(ma_trận1, ma_trận2)', 'Tích hai ma trận'],
  ['FREQUENCY', 'Thống kê', 'FREQUENCY(dữ_liệu, các_mốc)', 'Đếm số giá trị rơi vào từng khoảng'],
  ['CHOOSE', 'Tra cứu', 'CHOOSE(chỉ_số, giá_trị1, giá_trị2, …)', 'Chọn theo thứ tự'],
  ['ROW', 'Tra cứu', 'ROW([ô])', 'Số hàng'],
  ['COLUMN', 'Tra cứu', 'COLUMN([ô])', 'Số cột'],
  ['ROWS', 'Tra cứu', 'ROWS(vùng)', 'Số hàng của vùng'],
  ['COLUMNS', 'Tra cứu', 'COLUMNS(vùng)', 'Số cột của vùng'],
  ['SUM', 'Toán', 'SUM(số1, …)', 'Tính tổng'],
  ['SUMIF', 'Toán', 'SUMIF(vùng, điều_kiện, [vùng_tổng])', 'Tổng có một điều kiện'],
  ['SUMIFS', 'Toán', 'SUMIFS(vùng_tổng, vùng_đk1, đk1, …)', 'Tổng có nhiều điều kiện'],
  ['SUMPRODUCT', 'Toán', 'SUMPRODUCT(vùng1, vùng2, …)', 'Tổng các tích'],
  ['SUBTOTAL', 'Toán', 'SUBTOTAL(mã_hàm, vùng1, …)', 'Tổng phụ (9 = tổng, 1 = trung bình, 2 = đếm…)'],
  ['PRODUCT', 'Toán', 'PRODUCT(số1, …)', 'Tích'],
  ['ROUND', 'Toán', 'ROUND(số, số_chữ_số)', 'Làm tròn'],
  ['ROUNDUP', 'Toán', 'ROUNDUP(số, số_chữ_số)', 'Làm tròn lên'],
  ['ROUNDDOWN', 'Toán', 'ROUNDDOWN(số, số_chữ_số)', 'Làm tròn xuống'],
  ['MROUND', 'Toán', 'MROUND(số, bội_số)', 'Làm tròn tới bội số gần nhất'],
  ['CEILING', 'Toán', 'CEILING(số, bội_số)', 'Làm tròn lên tới bội số'],
  ['FLOOR', 'Toán', 'FLOOR(số, bội_số)', 'Làm tròn xuống tới bội số'],
  ['INT', 'Toán', 'INT(số)', 'Phần nguyên'],
  ['TRUNC', 'Toán', 'TRUNC(số, [số_chữ_số])', 'Cắt bỏ phần thập phân'],
  ['MOD', 'Toán', 'MOD(số, số_chia)', 'Số dư'],
  ['ABS', 'Toán', 'ABS(số)', 'Giá trị tuyệt đối'],
  ['SQRT', 'Toán', 'SQRT(số)', 'Căn bậc hai'],
  ['POWER', 'Toán', 'POWER(số, số_mũ)', 'Lũy thừa'],
  ['RAND', 'Toán', 'RAND()', 'Số ngẫu nhiên 0–1'],
  ['RANDBETWEEN', 'Toán', 'RANDBETWEEN(nhỏ_nhất, lớn_nhất)', 'Số nguyên ngẫu nhiên'],
  ['AVERAGE', 'Thống kê', 'AVERAGE(số1, …)', 'Trung bình cộng'],
  ['AVERAGEIF', 'Thống kê', 'AVERAGEIF(vùng, điều_kiện, [vùng_tính])', 'Trung bình có điều kiện'],
  ['AVERAGEIFS', 'Thống kê', 'AVERAGEIFS(vùng_tính, vùng_đk1, đk1, …)', 'Trung bình nhiều điều kiện'],
  ['COUNT', 'Thống kê', 'COUNT(giá_trị1, …)', 'Đếm ô có số'],
  ['COUNTA', 'Thống kê', 'COUNTA(giá_trị1, …)', 'Đếm ô không trống'],
  ['COUNTBLANK', 'Thống kê', 'COUNTBLANK(vùng)', 'Đếm ô trống'],
  ['COUNTIF', 'Thống kê', 'COUNTIF(vùng, điều_kiện)', 'Đếm có điều kiện'],
  ['COUNTIFS', 'Thống kê', 'COUNTIFS(vùng1, đk1, …)', 'Đếm nhiều điều kiện'],
  ['MAX', 'Thống kê', 'MAX(số1, …)', 'Lớn nhất'],
  ['MIN', 'Thống kê', 'MIN(số1, …)', 'Nhỏ nhất'],
  ['MAXIFS', 'Thống kê', 'MAXIFS(vùng_tính, vùng_đk1, đk1, …)', 'Lớn nhất có điều kiện'],
  ['MINIFS', 'Thống kê', 'MINIFS(vùng_tính, vùng_đk1, đk1, …)', 'Nhỏ nhất có điều kiện'],
  ['LARGE', 'Thống kê', 'LARGE(vùng, k)', 'Giá trị lớn thứ k'],
  ['SMALL', 'Thống kê', 'SMALL(vùng, k)', 'Giá trị nhỏ thứ k'],
  ['RANK', 'Thống kê', 'RANK(số, vùng, [thứ_tự])', 'Xếp hạng (0 = giảm dần)'],
  ['MEDIAN', 'Thống kê', 'MEDIAN(số1, …)', 'Trung vị'],
  ['MODE', 'Thống kê', 'MODE(số1, …)', 'Giá trị xuất hiện nhiều nhất'],
  ['STDEV.S', 'Thống kê', 'STDEV.S(số1, …)', 'Độ lệch chuẩn mẫu'],
  ['STDEV.P', 'Thống kê', 'STDEV.P(số1, …)', 'Độ lệch chuẩn tổng thể'],
  ['VAR.S', 'Thống kê', 'VAR.S(số1, …)', 'Phương sai mẫu'],
  ['PERCENTILE', 'Thống kê', 'PERCENTILE(vùng, k)', 'Phân vị k (0–1)'],
  ['QUARTILE', 'Thống kê', 'QUARTILE(vùng, 0–4)', 'Tứ phân vị'],
  ['CORREL', 'Thống kê', 'CORREL(vùng1, vùng2)', 'Hệ số tương quan'],
  ['ISBLANK', 'Thông tin', 'ISBLANK(giá_trị)', 'Ô trống?'],
  ['ISNUMBER', 'Thông tin', 'ISNUMBER(giá_trị)', 'Là số?'],
  ['ISTEXT', 'Thông tin', 'ISTEXT(giá_trị)', 'Là chuỗi?'],
  ['ISERROR', 'Thông tin', 'ISERROR(giá_trị)', 'Là lỗi bất kỳ?'],
  ['ERROR.TYPE', 'Thông tin', 'ERROR.TYPE(giá_trị_lỗi)', 'Số thứ tự của loại lỗi (2 = #DIV/0!, 7 = #N/A)'],
  ['ISNA', 'Thông tin', 'ISNA(giá_trị)', 'Là lỗi #N/A?'],
  ['NA', 'Thông tin', 'NA()', 'Trả về lỗi #N/A'],
  ...MORE_CATALOG,
];
export const FN_NAMES = new Set(Object.keys(FN).concat(['ROW', 'COLUMN', 'OFFSET', 'INDIRECT']));

export function evaluate(formula: string, book: Book, sheet: number, visiting: Set<string>, here?: string): Val {
  const toks = tokensOf(book.tables?.length ? resolveStructured(formula, book, sheet, here) : formula, book, sheet);
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];

  const sheetIdx = (name: string | undefined) => {
    if (name === undefined) return sheet;
    const k = book.names.findIndex((n) => n.toLowerCase() === name.toLowerCase());
    if (k < 0) {
      // '[n]Trang'!A1: sổ ngoài – dùng giá trị Excel lưu sẵn trong tệp
      if (book.external && /^\[\d+\]/.test(name) && book.external(name, 'A1') !== null) return extIndex(book, name);
      throw new FErr('#REF!');
    }
    return k;
  };
  const me = here !== undefined ? sheet + '!' + here : undefined;
  const memo = memoOf(book);
  const cellVal = (s: number, a: string): Val => { if (me) noteCell(memo, s + '!' + a, me); return getValue(book, s, a, visiting); };
  /** Ô cuối có dữ liệu của cả sổ (mọi trang dùng chung một mốc để các vùng cả cột ở các trang khác nhau cùng cỡ, như
      SUMPRODUCT(('Trang 1'!A:A=x)*'Trang 2'!B:B)); sổ không cho biết phạm vi thì dừng ở 10.000 hàng, cột ZZ */
  let bookExt: [number, number] | undefined;
  const extOf = (): [number, number] => {
    if (bookExt) return bookExt;
    if (!book.extent) return (bookExt = [9999, 701]);
    let r = 0, c = 0;
    for (let s = 0; s < book.names.length; s++) { const e = book.extent(s); if (e[0] > r) r = e[0]; if (e[1] > c) c = e[1]; }
    return (bookExt = [r, c]);
  };
  /** Vùng [ra..rb, ca..cb] → phần cần duyệt: cả cột/cả hàng chỉ tới ô cuối có dữ liệu */
  const clampRange = (ra: number, rb: number, ca: number, cb: number): [number, number] => [
    rb - ra + 1 > BIG_ROWS ? Math.max(ra, Math.min(rb, extOf()[0])) : rb,
    cb - ca + 1 > BIG_COLS ? Math.max(ca, Math.min(cb, extOf()[1])) : cb,
  ];
  const rangeVals = (tk: Tok): Arr => {
    const s1 = sheetIdx(tk.sheet), s2 = tk.sheet2 ? sheetIdx(tk.sheet2) : s1;
    const a = parseAddr(tk.v)!, b = tk.to ? parseAddr(tk.to)! : a;
    const ra = Math.min(a[0], b[0]), rb0 = Math.max(a[0], b[0]), ca = Math.min(a[1], b[1]), cb0 = Math.max(a[1], b[1]);
    const [rb, cb] = clampRange(ra, rb0, ca, cb0);
    // vùng lớn dùng chung (bảng tra VLOOKUP, vùng SUMIF/COUNTIF…) chỉ dựng một lần cho mỗi phiên bản sổ
    const big = (rb - ra + 1) * (cb - ca + 1) >= 64;
    // phụ thuộc ghi theo cả vùng gốc (ô mới nhập dưới ô cuối vẫn làm công thức A:A tính lại); khóa có mốc đã cắt
    const rk = `${s1}:${s2}:${ra}:${rb}:${ca}:${cb}` + (rb !== rb0 || cb !== cb0 ? '*' : '');
    if (big || me) noteRange(memo, s1, s2, ra, rb0, ca, cb0, rk, me);
    if (big) { const hit = memo.ranges.get(rk); if (hit) return hit; }
    const out = rangeBuild(s1, s2, ra, rb, ca, cb);
    // vùng có ô đang tính dở (vòng lặp) thì không nhớ
    if (big && !out.some((v) => v instanceof ErrV && v.e === '#CIRC!')) memo.ranges.set(rk, out);
    return out;
  };
  const rangeBuild = (s1: number, s2: number, ra: number, rb: number, ca: number, cb: number): Arr => {
    const vals: (Val | ErrV)[] = [];
    for (let s = Math.min(s1, s2); s <= Math.max(s1, s2); s++)
      for (let r = ra; r <= rb; r++)
        for (let c = ca; c <= cb; c++) { try { vals.push(getValue(book, s, addr(r, c), visiting)); } catch (e) { if (e instanceof FErr) vals.push(new ErrV(e.message)); else throw e; } }
    const out = mkArr(vals, (rb - ra + 1) * (Math.abs(s2 - s1) + 1), cb - ca + 1);
    if (s1 === s2) out.origin = [ra, ca];
    return out;
  };
  /** Vùng của SUBTOTAL như Excel: bỏ ô chứa SUBTOTAL/AGGREGATE khác (không cộng hai lần), bỏ hàng bị Lọc ẩn;
      mã 101–111 bỏ cả hàng ẩn (lệnh Ẩn, nhóm thu gọn) */
  const subtotalVals = (tk: Tok, code: number): Arr => {
    const s1 = sheetIdx(tk.sheet), s2 = tk.sheet2 ? sheetIdx(tk.sheet2) : s1;
    const a = parseAddr(tk.v)!, b = tk.to ? parseAddr(tk.to)! : a;
    const ra = Math.min(a[0], b[0]), rb0 = Math.max(a[0], b[0]), ca = Math.min(a[1], b[1]), cb0 = Math.max(a[1], b[1]);
    const [rb, cb] = clampRange(ra, rb0, ca, cb0);
    if (me) noteRange(memo, s1, s2, ra, rb0, ca, cb0, `${s1}:${s2}:${ra}:${rb}:${ca}:${cb}` + (rb !== rb0 || cb !== cb0 ? '*' : ''), me);
    const vals: (Val | ErrV)[] = [];
    for (let s = Math.min(s1, s2); s <= Math.max(s1, s2); s++)
      for (let r = ra; r <= rb; r++) {
        const h = book.rowHidden?.(s, r) ?? 0;
        if (h === 2 || (h && code > 100)) continue;
        for (let c = ca; c <= cb; c++) {
          const ad = addr(r, c);
          if (/^=\s*(_xlfn\.)?(SUBTOTAL|AGGREGATE)\s*\(/i.test(book.raw(s, ad))) continue;
          try { vals.push(getValue(book, s, ad, visiting)); } catch (e) { if (e instanceof FErr) vals.push(new ErrV(e.message)); else throw e; }
        }
      }
    return mkArr(vals, vals.length, 1);
  };
  /** Bỏ qua một tham số khi nó gây lỗi giữa chừng (để IFERROR… nhận được lỗi) */
  const skipArg = () => {
    let d = 0;
    while (p < toks.length) {
      const t = toks[p];
      if (d === 0 && (t.t === ',' || t.t === ')')) return;
      if (t.t === '(') d++;
      if (t.t === ')') d--;
      p++;
    }
  };

  // ngữ pháp: so sánh > nối chuỗi > cộng trừ > nhân chia > lũy thừa > một ngôi > nguyên tố
  // Phép toán trên vùng tính theo từng phần tử như Excel (công thức mảng): ('Dữ liệu'!D2:D9=A2)*B2:B9 cho một mảng –
  // dùng trong SUMPRODUCT, SUM, AVERAGE… Ô lỗi trong mảng chỉ làm lỗi phần tử đó.
  const cmpOp = (o: string, l: Val, r: Val): Val => {
    if (l === '' && typeof r === 'number') l = 0; if (r === '' && typeof l === 'number') r = 0;
    const k = typeof l === 'number' && typeof r === 'number' ? cmpNum(l, r) : typeof l === 'number' ? -1 : typeof r === 'number' ? 1 : viCmp(String(l), String(r));
    return o === '=' ? k === 0 : o === '<>' ? k !== 0 : o === '<' ? k < 0 : o === '>' ? k > 0 : o === '<=' ? k <= 0 : k >= 0;
  };
  const cmp = (): V => {
    let l = cat();
    while (peek()?.t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().v)) {
      const o = next().v; const r = cat();
      l = L2(l, r, (a, b) => cmpOp(o, a, b));
    }
    return l;
  };
  const cat = (): V => {
    let l = add();
    while (peek()?.t === 'op' && peek().v === '&') { next(); l = L2(l, add(), (a, b) => str(a) + str(b)); }
    return l;
  };
  const add = (): V => {
    let l = mul();
    while (peek()?.t === 'op' && (peek().v === '+' || peek().v === '-')) {
      const o = next().v, r = mul();
      l = L2(l, r, o === '+' ? (a, b) => { const x = num(a); return nearZero(x + num(b), x); } : (a, b) => { const x = num(a); return nearZero(x - num(b), x); });
    }
    return l;
  };
  const mul = (): V => {
    let l = pow();
    while (peek()?.t === 'op' && (peek().v === '*' || peek().v === '/')) {
      const o = next().v, r = pow();
      l = L2(l, r, o === '*' ? (a, b) => num(a) * num(b) : (a, b) => { const d = num(b); if (d === 0) throw new FErr('#DIV/0!'); return num(a) / d; });
    }
    return l;
  };
  const pow = (): V => {
    let l = unary();
    while (peek()?.t === 'op' && peek().v === '^') { next(); l = L2(l, unary(), (a, b) => num(a) ** num(b)); }
    return l;
  };
  const unary = (): V => {
    if (peek()?.t === 'op' && peek().v === '-') { next(); return L1(unary(), (a) => -num(a)); }
    if (peek()?.t === 'op' && peek().v === '+') { next(); return L1(unary(), (a) => num(a)); }
    let v = atom();
    if (peek()?.t === 'op' && peek().v === '%') { next(); v = L1(v, (a) => num(a) / 100); }
    return v;
  };
  /** OFFSET, INDIRECT: kết quả là một tham chiếu, tính lại mỗi khi sổ đổi vì chỗ được trỏ tới không thấy trong công thức */
  const refFn = (fn: string): Tok => {
    if (me) memo.volatile.add(me);
    const more = (): Val | undefined => { if (peek()?.t !== ',') return undefined; next(); if (peek()?.t === ',' || peek()?.t === ')') return undefined; const v = cmp(); return (isArr(v) ? v[0] : v) as Val; };
    if (fn === 'INDIRECT') {
      const v = cmp(), a1 = more(); let t = str(isArr(v) ? v[0] : v).trim();
      if (a1 !== undefined && !truthy(a1)) t = t.replace(/R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?/gi, (_m, r?: string, c?: string) => { const h = here ? parseAddr(here)! : [0, 0], at1 = (x: string | undefined, b: number) => (!x ? b : x[0] === '[' ? b + +x.slice(1, -1) : +x - 1); return addr(at1(r, h[0]), at1(c, h[1])); });
      let ts: Tok[]; try { ts = tokenize(t, book, 0, sheet); } catch { throw new FErr('#REF!'); }
      while (ts.length > 2 && ts[0].t === '(' && ts[ts.length - 1].t === ')') ts = ts.slice(1, -1);
      if (ts.length !== 1 || ts[0].t !== 'ref') throw new FErr('#REF!');
      return ts[0];
    }
    let b = next(); const inner = b?.t === 'fn' && (b.v === 'OFFSET' || b.v === 'INDIRECT');
    if (inner) { const f2 = b.v; if (next()?.t !== '(') throw new FErr('#VALUE!'); b = refFn(f2); if (next()?.t !== ')') throw new FErr('#VALUE!'); }
    if (b?.t !== 'ref' || b.sheet2) throw new FErr('#VALUE!');
    const p0 = parseAddr(b.v)!, p1 = b.to ? parseAddr(b.to)! : p0, dr = Math.trunc(num(more() ?? 0)), dc = Math.trunc(num(more() ?? 0)), hh = more(), ww = more();
    const h = hh === undefined ? p1[0] - p0[0] + 1 : Math.trunc(num(hh)), w = ww === undefined ? p1[1] - p0[1] + 1 : Math.trunc(num(ww));
    if (!h || !w) throw new FErr('#REF!');
    let r0 = p0[0] + dr, c0 = p0[1] + dc, r1 = r0 + h - Math.sign(h), c1 = c0 + w - Math.sign(w);
    if (r1 < r0) [r0, r1] = [r1, r0]; if (c1 < c0) [c0, c1] = [c1, c0];
    if (r0 < 0 || c0 < 0 || r1 > 1048575 || c1 > 16383) throw new FErr('#REF!');
    return { t: 'ref', v: addr(r0, c0), sheet: b.sheet, ...(r1 > r0 || c1 > c0 ? { to: addr(r1, c1) } : {}) };
  };
  /** đang ở trong tham số nhận mảng của một hàm (SUMPRODUCT, SUM, INDEX…): vùng được tính từng phần tử; ngoài ra lấy ô cùng hàng/cột */
  const cse = !!(here && book.isArray?.(sheet, here)); let inArr = cse ? 1 : 0, inSp = 0;
  if (me) memo.arr.delete(me);
  const wideRef = (v: V) => isArr(v) && v.length > 1 && !v.cst;
  const needCse = (l: V, r?: V) => { if (me && inArr && (wideRef(l) || (r !== undefined && wideRef(r)))) memo.arr.add(me); };
  const cst = (x: V, ...from: V[]): V => { if (isArr(x) && from.every((v) => !wideRef(v))) x.cst = true; return x; };
  const L2 = (l: V, r: V, fn: (a: Val, b: Val) => Val): V => { if (!inSp) needCse(l, r); return isArr(l) || isArr(r) ? cst(lift2(l, r, fn), l, r) : fn(l, r); };
  const L1 = (v: V, fn: (a: Val) => Val): V => { if (!inSp) needCse(v); return isArr(v) ? cst(lift1(v, fn), v) : fn(v); };
  const callFn = (name: string, f: (a: Arg[]) => V, args: Arg[]): V => {
    const at0 = eachAt(name); if (!at0) return f(args);
    const pick = (i: number) => at0(i) && (!BY_FIRST.has(name) || i === 0), wide = (v: Arg | undefined): v is Arr => isArr(v) && v.length > 1;
    if (!args.some((v, i) => pick(i) && wide(v))) return f(args);
    if (!inArr && here) {
      const h = parseAddr(here)!;
      args = args.map((v, i) => {
        if (!pick(i) || !wide(v) || !v.origin) return v;
        const r = h[0] - v.origin[0], c = h[1] - v.origin[1];
        return v.cols === 1 && r >= 0 && r < v.rows ? v[r] : v.rows === 1 && c >= 0 && c < v.cols ? v[c] : v;
      }) as Arg[];
      if (!args.some((v, i) => pick(i) && wide(v))) { if (!LAZY.has(name)) { const bad = args.find(isErr); if (bad) raise(bad as ErrV); } return f(args); }
    }
    if (!inSp || BY_FIRST.has(name)) args.forEach((v, i) => { if (at0(i) && !isErr(v)) needCse(v as V); });
    const L = args.map((v, i) => (at0(i) && isArr(v) ? v : null)), rows = Math.max(...L.map((v) => v?.rows ?? 1)), cols = Math.max(...L.map((v) => v?.cols ?? 1)), lazy = LAZY.has(name);
    const out: (Val | ErrV)[] = new Array(rows * cols);
    for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) {
      const a = args.map((v, k) => (L[k] ? cellOf(L[k]!, i, j) : v)) as Arg[], bad = lazy ? undefined : a.find((v, k) => at0(k) && isErr(v));
      const x = bad ? (bad as ErrV) : safe(() => f(a) as Val); out[i * cols + j] = isArr(x) ? (x as Arr)[0] : x;
    }
    const res = mkArr(out, rows, cols), o = L.find((v) => v && v.rows === rows && v.cols === cols && v.origin); if (o) res.origin = o.origin;
    return cst(res, ...(L.filter(Boolean) as Arr[]));
  };
  const constArr = (s: string): Arr => {
    const R = (s.match(/(?:"(?:[^"]|"")*"|[^";])+/g) ?? []).map((r) => (r.match(/(?:"(?:[^"]|"")*"|[^",])+/g) ?? []).map((x): Val | ErrV => {
      const t = x.trim(); if (t[0] === '"') return t.slice(1, -1).replace(/""/g, '"');
      if (/^(true|false)$/i.test(t)) return /^true$/i.test(t); if (t[0] === '#') return new ErrV(t); const n = Number(t); if (t === '' || isNaN(n)) throw new FErr('#VALUE!'); return n;
    }));
    if (!R.length || R.some((r) => r.length !== R[0].length)) throw new FErr('#VALUE!');
    return Object.assign(mkArr(R.flat(), R.length, R[0].length), { cst: true });
  };
  const atom = (): V => {
    const tk = next();
    if (!tk) throw new FErr('#VALUE!');
    if (tk.t === 'num') return tk.v === 'TRUE' ? true : tk.v === 'FALSE' ? false : Number(tk.v);
    if (tk.t === 'str') { if (tk.v.startsWith('\u0000')) throw new FErr(tk.v.slice(1)); return tk.v; }
    if (tk.t === 'ref') {
      if (tk.to || tk.sheet2) { const r = rangeVals(tk); if (r.length === 1) { if (isErr(r[0])) raise(r[0]); return r[0] as Val; } return r; }
      return cellVal(sheetIdx(tk.sheet), tk.v);
    }
    if (tk.t === 'arr') { const v = constArr(tk.v); return v.length === 1 && !isErr(v[0]) ? (v[0] as Val) : v; }
    if (tk.t === '(') { const v = cmp(); if (next()?.t !== ')') throw new FErr('#VALUE!'); return v; }
    if (tk.t === 'fn') {
      if (next()?.t !== '(') throw new FErr('#VALUE!');
      if (tk.v === 'ROW' || tk.v === 'COLUMN') {
        const t = peek();
        let pos: [number, number] | null = null, q: Tok | undefined;
        if (t?.t === 'ref') { next(); q = t; } else if (t?.t === 'fn' && (t.v === 'OFFSET' || t.v === 'INDIRECT')) { next(); if (next()?.t !== '(') throw new FErr('#VALUE!'); q = refFn(t.v); if (next()?.t !== ')') throw new FErr('#VALUE!'); }
        if (q) {
          pos = parseAddr(q.v); const z = q.to ? parseAddr(q.to) : pos;
          if (pos && z && !z.every((v, i) => v === pos![i])) {
            if (next()?.t !== ')') throw new FErr('#VALUE!');
            // vùng: dãy số hàng (số cột) – ROW(1:10), ROW(INDIRECT("1:"&n))
            const k = tk.v === 'ROW' ? 0 : 1, n = Math.abs(z[k] - pos[k]) + 1, s = Math.min(pos[k], z[k]) + 1, res = mkArr(Array.from({ length: n }, (_, i) => s + i), k ? 1 : n, k ? n : 1);
            if (q === t) res.origin = [Math.min(pos[0], z[0]), Math.min(pos[1], z[1])]; if (n === 1) return res[0] as Val;
            return res;
          }
        } else if (here) pos = parseAddr(here);
        if (next()?.t !== ')' || !pos) throw new FErr('#VALUE!');
        return tk.v === 'ROW' ? pos[0] + 1 : pos[1] + 1;
      }
      if (tk.v === 'OFFSET' || tk.v === 'INDIRECT') {
        const r = refFn(tk.v); if (next()?.t !== ')') throw new FErr('#VALUE!');
        if (r.to) { const v = rangeVals(r); if (v.length === 1) { if (isErr(v[0])) raise(v[0]); return v[0] as Val; } return v; }
        return cellVal(sheetIdx(r.sheet), r.v);
      }
      const f = FN[tk.v];
      if (!f) throw new FErr('#NAME?');
      if (me && VOLATILE.has(tk.v)) memo.volatile.add(me);
      const args: Arg[] = [], arr0 = inArr, sp0 = inSp, one = eachAt(tk.v); if (tk.v === 'SUMPRODUCT' || tk.v === 'LOOKUP') inSp = 1;
      while (peek() && peek().t !== ')') {
        const t = peek(), start = p; inArr = arr0 + (one?.(args.length) ? 0 : 1);
        if (t.t === ',') { args.push(''); next(); continue; }
        try {
          // một tham chiếu vùng đứng riêng làm tham số: truyền nguyên vùng (giữ số hàng, cột)
          if (tk.v === 'SUBTOTAL' && args.length > 0 && t.t === 'ref' && (toks[p + 1]?.t === ',' || toks[p + 1]?.t === ')')) { next(); args.push(subtotalVals(t, num(args[0] as Val))); }
          else if (t.t === 'ref' && (toks[p + 1]?.t === ',' || toks[p + 1]?.t === ')')) { next(); args.push(t.to || t.sheet2 ? rangeVals(t) : (() => { try { return cellVal(sheetIdx(t.sheet), t.v); } catch (e) { if (e instanceof FErr) return new ErrV(e.message); throw e; } })()); }
          else if (t.t === '(' && toks[p + 1]?.t === 'ref' && toks[p + 2]?.t === ')' && (toks[p + 3]?.t === ',' || toks[p + 3]?.t === ')')) { next(); const r = next(); next(); args.push(r.to || r.sheet2 ? rangeVals(r) : cellVal(sheetIdx(r.sheet), r.v)); }
          else args.push(cmp());
        } catch (e) {
          if (!(e instanceof FErr)) throw e;
          p = start; skipArg();
          args.push(new ErrV(e.message));
        }
        if (peek()?.t === ',') next();
      }
      inArr = arr0; inSp = sp0;
      if (next()?.t !== ')') throw new FErr('#VALUE!');
      if (!LAZY.has(tk.v)) { const bad = args.find(isErr); if (bad) raise(bad as ErrV); }
      const out = callFn(tk.v, f, args) as Val | Arr;
      if (isErr(out)) raise(out);
      if (isArr(out)) { if (out.length === 1) { const v = out[0]; if (isErr(v)) raise(v); return v as Val; } return out; }
      return out;
    }
    throw new FErr('#VALUE!');
  };
  const v = cmp();
  if (p < toks.length) throw new FErr('#VALUE!');
  if (isArr(v)) {
    // kết quả mảng trong một ô: vùng một cột/một hàng lấy phần tử cùng hàng/cột với ô công thức (giao ngầm định như Excel),
    // còn lại lấy phần tử đầu
    let x: Val | ErrV | undefined = v[0];
    const h = here && !cse ? parseAddr(here) : null;
    if (cse) { /* phần tử đầu */ } else if (h && v.rows > 1 && v.cols === 1 && v.origin && h[0] >= v.origin[0] && h[0] < v.origin[0] + v.rows) x = v[h[0] - v.origin[0]];
    else if (h && v.cols > 1 && v.rows === 1 && v.origin && h[1] >= v.origin[1] && h[1] < v.origin[1] + v.cols) x = v[h[1] - v.origin[1]];
    else if (v.length > 1 && v.origin) throw new FErr('#VALUE!');
    if (x === undefined) throw new FErr('#VALUE!');
    if (isErr(x)) return raise(x);
    return x;
  }
  return v;
}

/** mọi hàm trong công thức đều tính được trong P.Office */
/** Các vùng một công thức dùng tới (tên vùng và tham chiếu có cấu trúc đã đổi ra vùng thật) – cho lệnh truy vết */
export function rangesOf(formula: string, book: Book, sheet: number, here?: string): { s: number; r0: number; c0: number; r1: number; c1: number }[] {
  const out: { s: number; r0: number; c0: number; r1: number; c1: number }[] = [];
  let ts: Tok[]; try { const f = formula.replace(/^=/, ''); ts = tokensOf(f.includes('[') ? resolveStructured(f, book, sheet, here) : f, book, sheet); } catch { return out; }
  const at = (n?: string) => (n === undefined ? sheet : book.names.findIndex((x) => x.toLowerCase() === n.toLowerCase()));
  for (const t of ts) {
    if (t.t !== 'ref') continue;
    const a = parseAddr(t.v), b = t.to ? parseAddr(t.to) : a, i = at(t.sheet), j = t.sheet2 ? at(t.sheet2) : i; if (!a || !b || i < 0 || j < 0) continue;
    for (let s = Math.min(i, j); s <= Math.max(i, j); s++) { const x = { s, r0: Math.min(a[0], b[0]), c0: Math.min(a[1], b[1]), r1: Math.max(a[0], b[0]), c1: Math.max(a[1], b[1]) }; if (!out.some((y) => y.s === x.s && y.r0 === x.r0 && y.c0 === x.c0 && y.r1 === x.r1 && y.c1 === x.c1)) out.push(x); }
  }
  return out;
}
export const canCalc = (f: string) => (f.replace(/"(?:[^"]|"")*"/g, '').match(/[A-Za-z][\w.]*(?=\s*\()/g) ?? []).every((n) => { const u = n.toUpperCase(); return !!FN[u] || /^(ROW|COLUMN|OFFSET|INDIRECT)$/.test(u); });
/** ô cần ghi thành công thức mảng để Excel tính ra cùng kết quả (sau khi đã tính ô đó) */
export const needsArray = (book: Book, sheet: number, a: string) => !!MEMO.get(book)?.arr.has(sheet + '!' + a);

export function getValue(book: Book, sheet: number, a: string, visiting = new Set<string>()): Val {
  if (sheet >= EXT_BASE) {
    const v = book.external?.(EXT_NAMES.get(book)?.[sheet - EXT_BASE] ?? '', a);
    if (v instanceof ErrV) throw new FErr(v.e);
    if (v === undefined || v === null) { BLANK_HITS++; return ''; }
    return v;
  }
  const key = sheet + '!' + a;
  const m = memoOf(book);
  const hit = m.vals.get(key);
  if (hit !== undefined) { if (hit instanceof ErrV) throw new FErr(hit.e); if (hit === '' && book.raw(sheet, a) === '') BLANK_HITS++; return hit; }
  if (visiting.size === 0) {
    // lời gọi gốc (vẽ ô, thanh trạng thái…): nếu chuỗi phụ thuộc sâu hàng chục nghìn ô (cộng dồn) làm tràn ngăn xếp
    // thì tính trước các ô công thức theo thứ tự hàng (ô trên có kết quả trước) rồi tính lại – như Excel tính theo chuỗi
    try { return calcValue(book, sheet, a, visiting, key, m); }
    catch (e) {
      if (!(e instanceof RangeError) || m.warmed) throw e;
      // tính trước trang của ô trước (thường đủ cho chuỗi cộng dồn trong một trang), chưa đủ thì cả sổ
      try { warm(book, sheet); return calcValue(book, sheet, a, new Set(), key, m); }
      catch (e2) { if (!(e2 instanceof RangeError)) throw e2; }
      m.warmed = true; warm(book);
      return calcValue(book, sheet, a, new Set(), key, m);
    }
  }
  return calcValue(book, sheet, a, visiting, key, m);
}
/** Tính trước mọi ô công thức (thứ tự hàng → cột, rồi ngược lại cho chuỗi trỏ xuống dưới); ô vẫn quá sâu thì bỏ qua */
function warm(book: Book, only?: number) {
  if (!book.formulas) return;
  for (const pass of [false, true])
    for (let si = 0; si < book.names.length; si++) {
      if (only !== undefined && si !== only) continue;
      const list = book.formulas(si);
      for (let i = 0; i < list.length; i++) {
        const a = pass ? list[list.length - 1 - i] : list[i];
        try { calcValue(book, si, a, new Set(), si + '!' + a, memoOf(book)); } catch { /* lỗi công thức đã nhớ; tràn ngăn xếp: lượt sau */ }
      }
    }
}
function calcValue(book: Book, sheet: number, a: string, visiting: Set<string>, key: string, m: Memo): Val {
  const hit = m.vals.get(key);
  if (hit !== undefined) { if (hit instanceof ErrV) throw new FErr(hit.e); return hit; }
  const v = calcRaw(book, sheet, a, visiting, key, m);
  m.vals.set(key, v);
  return v;
}
/** công thức có thể ra chữ rỗng thật: chuỗi, phép &, hàm chữ, hàm thông tin/tra cứu trả chữ */
/** số lần đọc trúng ô trống thật (không phải ô có công thức ra "") */
let BLANK_HITS = 0;
const TEXTY = /["&]|\b(T|TEXT|TEXTJOIN|CONCAT|CONCATENATE|LEFT|RIGHT|MID|LEFTB|RIGHTB|MIDB|TRIM|CLEAN|SUBSTITUTE|REPLACE|UPPER|LOWER|PROPER|REPT|CHAR|UNICHAR|FIXED|DOLLAR|FORMULATEXT|CELL|INFO|HYPERLINK|TEXTBEFORE|TEXTAFTER|NUMBERVALUE|ENCODEURL)\s*\(/i;
function calcRaw(book: Book, sheet: number, a: string, visiting: Set<string>, key: string, m: Memo): Val {
  const raw = book.raw(sheet, a);
  if (raw === '') { BLANK_HITS++; return ''; }
  if (!raw.startsWith('=')) {
    if (raw.startsWith("'")) return raw.slice(1);
    const n = Number(raw);
    if (raw.trim() !== '' && !isNaN(n)) return n;
    const d = parseDate(raw);
    if (d !== null) return d;
    const u = raw.toUpperCase();
    return u === 'TRUE' ? true : u === 'FALSE' ? false : raw;
  }
  if (visiting.has(key)) throw new FErr('#CIRC!');
  visiting.add(key);
  try {
    if (book.dataTable && /^=TABLE\(/i.test(raw)) { m.volatile.add(key); return book.dataTable(sheet, a); }
    const b0 = BLANK_HITS;
    const v = evaluate(raw.slice(1), book, sheet, visiting, a);
    // Như Excel: công thức trả về một ô TRỐNG (=A1, =IF(…,$N8,…), tra cứu ra ô trống) cho 0, không phải chữ rỗng.
    // Chỉ chữ rỗng thật ("" , phép &, hàm chữ, ô khác có công thức ra "") mới giữ "".
    if (v === '' && BLANK_HITS > b0 && !TEXTY.test(raw)) return 0;
    return v;
  } catch (e) {
    // lỗi công thức (#N/A, #DIV/0!…) cũng nhớ; vòng lặp (#CIRC!) chỉ nhớ ở ô gốc của vòng
    if (e instanceof FErr && e.message !== '#NAME?' && (e.message !== '#CIRC!' || visiting.size === 1)) m.vals.set(key, new ErrV(e.message));
    // Hàm chưa hỗ trợ: dùng giá trị đã tính đọc từ tệp (Mục 5.16), để ô và các ô phụ thuộc vẫn hiển thị đúng
    if (e instanceof FErr && e.message === '#NAME?' && book.cached) {
      const cv = book.cached(sheet, a);
      if (cv !== undefined) { const n = Number(cv); return cv.trim() !== '' && !isNaN(n) ? n : cv.toUpperCase() === 'TRUE' ? true : cv.toUpperCase() === 'FALSE' ? false : cv; }
    }
    throw e;
  } finally {
    visiting.delete(key);
  }
}

/* ---------- mã định dạng số tùy chỉnh: xem numfmt.ts ---------- */
/** Định dạng số theo mã kiểu Excel: #,##0; #,##0.00 "VNĐ"; 0000; 0.0%; dd/mm/yyyy; hh:mm; [Đỏ]… */
export function formatCode(v: number, code: string): string { return formatNumber(v, code).text; }

const DATE_FN = /^=\s*(TODAY|DATE|EDATE|EOMONTH|WORKDAY)\s*\(/i;
/* Bộ định dạng số dùng lại: toLocaleString(tùy chọn) tạo Intl.NumberFormat mới mỗi lần gọi – với 2.000 ô hiện trên màn
   hình mỗi lần vẽ lại tốn ~1 giây; dùng lại theo (min, max) chữ số thập phân nhanh hơn ~50 lần. */
const NF_CACHE = new Map<string, Intl.NumberFormat>();
const nf = (min: number, max: number) => { const k = min + ':' + max; let f = NF_CACHE.get(k); if (!f) { f = new Intl.NumberFormat('vi-VN', { minimumFractionDigits: min, maximumFractionDigits: Math.max(min, max) }); NF_CACHE.set(k, f); } return f; };
const NF_PLAIN = new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 10, useGrouping: false });
export type Shown = { text: string; num: boolean; err: boolean; /** màu theo mã định dạng ([Red]…) */ color?: string; /** vị trí lấp đầy (*x) */ star?: number };
export function display(book: Book, sheet: number, a: string, fmt?: string): Shown {
  try {
    // định dạng Văn bản: hiện đúng chữ đã nhập; dấu ' đầu (đánh dấu chữ dạng số, như Excel) không hiện
    if (fmt === 'text') { const r = book.raw(sheet, a); return { text: r.startsWith("'") ? r.slice(1) : r, num: false, err: false }; }
    const v = getValue(book, sheet, a);
    if (typeof v === 'number') {
      let text: string;
      let x: NumFmtOut | undefined;
      const raw = book.raw(sheet, a);
      if (!fmt && (DATE_FN.test(raw) || (!raw.startsWith('=') && parseDate(raw) !== null))) fmt = 'date';
      if (!fmt && /^=\s*NOW\s*\(/i.test(raw)) fmt = 'c:dd/mm/yyyy hh:mm';
      const dec = /^(number|currency|percent)(\d)$/.exec(fmt ?? '');
      const d = dec ? +dec[2] : undefined;
      const kind = dec ? dec[1] : fmt;
      if (kind?.startsWith('c:')) { x = formatNumber(v, kind.slice(2)); text = x.text; }
      else if (kind === 'percent') text = nf(d ?? 0, d ?? 2).format(v * 100) + '%';
      else if (kind === 'currency') text = nf(d ?? 0, d ?? 0).format(v) + ' ₫';
      else if (kind === 'number') text = nf(d ?? 2, d ?? 2).format(v);
      else if (kind === 'int') text = nf(0, 0).format(v);
      else if (kind === 'date') text = formatDateCode(v, 'dd/mm/yyyy');
      else text = NF_PLAIN.format(v);
      return x?.color || x?.star !== undefined ? { text, num: true, err: false, ...(x.color ? { color: x.color } : {}), ...(x.star !== undefined ? { star: x.star } : {}) } : { text, num: true, err: false };
    }
    if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', num: false, err: false };
    if (v !== '' && fmt?.startsWith('c:')) {
      const x = formatTextCode(v, fmt.slice(2));
      return { text: x.text, num: false, err: false, ...(x.color ? { color: x.color } : {}), ...(x.star !== undefined ? { star: x.star } : {}) };
    }
    return { text: v, num: false, err: /^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!)$/.test(v) && !book.raw(sheet, a).startsWith("'") }; // mã lỗi tệp đã lưu (hàm chưa tính được, ô ghi thẳng mã lỗi): căn giữa như lỗi tính ra
  } catch (e) {
    return { text: e instanceof FErr ? e.message : '#VALUE!', num: false, err: true };
  }
}

/** Công thức gõ theo cách viết Việt Nam: =IF(A1>1,5;"a";"b") có dấu ; ngăn tham số thì dấu phẩy giữa hai chữ số là dấu thập phân;
    không có dấu ; thì chỉ dấu phẩy nằm ngoài mọi ngoặc (=A1*1,5) là thập phân. Dạng lưu luôn là dấu phẩy ngăn tham số, dấu chấm thập phân. */
export function viArgs(f: string): string {
  const parts = f.split(/("(?:[^"]|"")*"|'(?:[^']|'')*'|\{[^}]*\}|\[(?:[^[\]]|\[[^[\]]*\])*\])/);
  const semi = parts.some((s, i) => i % 2 === 0 && s.includes(';'));
  if (!semi && !f.includes(',') && !f.includes('\\')) return f;
  let depth = 0;
  return parts.map((s, i) => {
    // hằng mảng kiểu Việt Nam {1\2,5;3\4}: \ ngăn cột, dấu phẩy là thập phân
    if (i % 2) return s[0] === '{' && s.includes('\\') ? s.replace(/(\d),(\d)/g, '$1.$2').replace(/\\/g, ',') : s;
    let out = '';
    for (let k = 0; k < s.length; k++) {
      const c = s[k]; if (c === '(') depth++; else if (c === ')') depth--;
      if (semi && c === ';') out += ',';
      else if (c === ',' && (semi || depth === 0) && /\d/.test(s[k - 1] ?? '') && /\d/.test(s[k + 1] ?? '')) out += '.';
      else out += c;
    }
    return out;
  }).join('');
}

/** Chuẩn hóa công thức khi nhập xong như Excel: tên hàm và tham chiếu ô viết hoa (=i9+sum(a1:a3) → =I9+SUM(A1:A3));
    chuỗi trong ngoặc kép và tên trang trong ngoặc đơn giữ nguyên. */
export function normalizeFormula(f0: string): string {
  if (!f0.startsWith('=')) return f0;
  const f = viArgs(f0);
  return f.split(/('(?:[^']|'')*'|"[^"]*")/).map((seg, i) => (i % 2 ? seg : seg
    .replace(/(^|[^\wÀ-ỹ.])([a-zA-Z][\w.]*)(?=\s*\()/g, (m, pre: string, name: string) => (FN[name.toUpperCase()] ? pre + name.toUpperCase() : m))
    .replace(/(^|[^\wÀ-ỹ.])(\$?)([a-zA-Z]{1,3})(\$?)(\d+)(?![\d(\wÀ-ỹ])/g, (m, pre: string, a: string, col: string, b: string, row: string) => (parseAddr(col + row) ? pre + a + col.toUpperCase() + b + row : m)))).join('');
}

/* Định dạng số tự theo ô tham chiếu (như Excel): ô đang Chung (General) nhập công thức tham chiếu ô ngày/giờ, tiền tệ
   hoặc phần trăm thì kết quả mang định dạng đó – =I9+I10 với I9 là 14/10/2026 cho 18/12/2026, không phải 46374.
   Hàm trả số đếm, năm, tháng, độ dài… (COUNT, YEAR, LEN…) không kế thừa. */
const NO_INHERIT = /^=\s*(COUNT|COUNTA|COUNTBLANK|COUNTIF|COUNTIFS|YEAR|MONTH|DAY|WEEKDAY|WEEKNUM|HOUR|MINUTE|SECOND|DATEDIF|DAYS|DAYS360|NETWORKDAYS|YEARFRAC|LEN|ROWS|COLUMNS|ROW|COLUMN|MATCH|RANK|RANK\.EQ|RANK\.AVG|TEXT|CONCAT|CONCATENATE|TEXTJOIN|FIND|SEARCH|ISNUMBER|ISTEXT|ISBLANK|ISERROR|AND|OR|NOT)\s*\(/i;
const NO_INHERIT_IN = new RegExp('(?<![\\wÀ-ỹ.])' + NO_INHERIT.source.replace(/^\^=\\s\*/, '').replace(/\\\($/, '') + '\\([^()]*\\)', 'i');
const inheritable = (fmt: string | undefined): boolean => {
  if (!fmt) return false;
  if (fmt === 'date' || fmt === 'int' || /^(currency|percent|number)\d?$/.test(fmt)) return true; // int, number: #,##0, #,##0.00 có dấu phân cách hàng nghìn
  if (!fmt.startsWith('c:')) return false;
  const code = fmt.slice(2).replace(/"[^"]*"|\\./g, '');
  // số có dấu phân cách hàng nghìn (gõ 1.234,5 thành #,##0.00): =A1*2 hiện 2.469,00 như Excel, không ra 2469 (KB-125)
  return /[dmyhs]/i.test(code.replace(/\[[^\]]*\]/g, '')) || /[%₫$€£¥]/.test(fmt) || /#,##0/.test(code);
};
/** Định dạng thực của một ô (đặt rõ, hoặc ngầm hiểu: nhập 14/10/2026, =TODAY(), =NOW()) */
export function effectiveFmt(raw: string, fmt?: string): string | undefined {
  if (fmt && fmt !== 'general') return fmt;
  if (DATE_FN.test(raw) || (!raw.startsWith('=') && parseDate(raw) !== null)) return 'date';
  if (/^=\s*NOW\s*\(/i.test(raw)) return 'c:dd/mm/yyyy hh:mm';
  return undefined;
}
export function inheritFmt(book: Book, sheet: number, f: string, fmtOf: (s: number, a: string) => string | undefined): string | undefined {
  if (!f.startsWith('=') || NO_INHERIT.test(f)) return undefined;
  const re = /(?:(?:'((?:[^']|'')+)'|([\wÀ-ỹ.]+))!)?(\$?[A-Z]{1,3}\$?\d+)(?![\d(\wÀ-ỹ])/gi;
  let body = f.replace(/"[^"]*"/g, (m) => ' '.repeat(m.length)), m: RegExpExecArray | null;
  // YEAR(C2), LEN(A1)… nằm giữa công thức: ô bên trong không truyền định dạng (=D2+YEAR(C2) là số, không phải ngày)
  while ((m = NO_INHERIT_IN.exec(body))) body = body.slice(0, m.index) + ' '.repeat(m[0].length) + body.slice(m.index + m[0].length);
  while ((m = re.exec(body))) {
    if (m.index > 0 && /[\wÀ-ỹ.$]/.test(body[m.index - 1]) && !m[1] && !m[2]) continue;
    const name = (m[1] ?? m[2])?.replace(/''/g, "'");
    const si = name ? book.names.findIndex((n) => n.toLowerCase() === name.toLowerCase()) : sheet;
    const a = m[3].replace(/\$/g, '').toUpperCase();
    if (si < 0 || !parseAddr(a)) continue;
    const ft = effectiveFmt(book.raw(si, a), fmtOf(si, a));
    if (inheritable(ft)) return ft;
  }
  return undefined;
}

/** Dời các tham chiếu tương đối trong công thức (sao chép, điền) */
export function shiftFormula(f: string, dr: number, dc: number): string {
  if (!f.startsWith('=')) return f;
  // bỏ qua chuỗi, tên trang trong nháy và phần trong ngoặc vuông của tham chiếu có cấu trúc (Bang[Q1] không phải ô Q1)
  return f.split(/(\[(?:[^[\]]|\[[^[\]]*\])*\]|'(?:[^']|'')*'|"[^"]*")/).map((seg, i) => (i % 2 ? seg : seg.replace(/(^|[^\wÀ-ỹ])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(\wÀ-ỹ])/g, (m, pre: string, ac: string, col: string, ar: string, row: string) => {
    const p = parseAddr(col + row);
    if (!p) return m;
    const r = ar ? p[0] : p[0] + dr;
    const c = ac ? p[1] : p[1] + dc;
    if (r < 0 || c < 0) return pre + '#REF!';
    return pre + ac + colName(c) + ar + (r + 1);
  })
    // cả cột A:B dời theo cột, cả hàng 1:2 dời theo hàng (phần có $ giữ nguyên) – như Excel khi điền sang phải/xuống dưới
    .replace(/(^|[^\wÀ-ỹ$:])(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![\d(\wÀ-ỹ])/g, (m, pre: string, a1: string, c1: string, a2: string, c2: string) => {
      const x = a1 ? colIndex(c1) : colIndex(c1) + dc, y = a2 ? colIndex(c2) : colIndex(c2) + dc;
      if (x < 0 || y < 0 || x >= XL_COLS || y >= XL_COLS) return pre + '#REF!';
      return pre + a1 + colName(x) + ':' + a2 + colName(y);
    })
    .replace(/(^|[^\wÀ-ỹ$:.])(\$?)(\d+):(\$?)(\d+)(?![\d(\wÀ-ỹ.])/g, (m, pre: string, a1: string, r1: string, a2: string, r2: string) => {
      const x = a1 ? +r1 : +r1 + dr, y = a2 ? +r2 : +r2 + dr;
      if (x < 1 || y < 1 || x > XL_ROWS || y > XL_ROWS) return pre + '#REF!';
      return pre + a1 + x + ':' + a2 + y;
    }))).join('');
}

/** Dán chuyển vị (hàng ↔ cột): độ lệch tương đối của tham chiếu đổi trục – "2 cột bên trái" thành "2 hàng phía trên"; tham chiếu $A$1 giữ nguyên */
export function transposeFormula(f: string, from: [number, number], to: [number, number]): string {
  if (!f.startsWith('=')) return f;
  return f.split(/(\[(?:[^[\]]|\[[^[\]]*\])*\]|'(?:[^']|'')*'|"[^"]*")/).map((seg, i) => (i % 2 ? seg : seg.replace(/(^|[^\wÀ-ỹ])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(\wÀ-ỹ])/g, (m, pre: string, ac: string, col: string, ar: string, row: string) => {
    const p = parseAddr(col + row);
    if (!p || (ac && ar)) return m;
    const r = ac ? p[1] : to[0] + p[1] - from[1], c = ar ? p[0] : to[1] + p[0] - from[0];
    return r < 0 || c < 0 ? pre + '#REF!' : pre + ar + colName(c) + ac + (r + 1);
  }))).join('');
}

/** Cắt – dán: vùng `rect` của trang `sheet` chuyển đi (dr, dc) sang trang `to`; tham chiếu tới ô nằm trọn trong vùng đi theo ô như Excel */
export type MoveOp = { sheet: string; rect: { r0: number; c0: number; r1: number; c1: number }; dr: number; dc: number; to: string };
/** homeAfter: trang chứa công thức sau khi dán (khác `home` khi chính ô công thức được chuyển sang trang khác) */
export function moveRefs(f: string, home: string, mv: MoveOp, homeAfter = home): string {
  if (!f.startsWith('=')) return f;
  const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
  const q = (n: string) => (/^[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*$/.test(n) && !/^[A-Z]{1,3}\d+$/i.test(n) ? n : `'${n.replace(/'/g, "''")}'`) + '!';
  return f.replace(SHIFT_RX, (m: string, q1: string | undefined, q2: string | undefined, qref: string | undefined, uref: string | undefined, off: number, s: string) => {
    const ref = qref ?? uref; if (!ref) return m;
    const prev = off > 0 ? s[off - 1] : '', next = s[off + m.length] ?? '';
    if (/[\w(À-ỹ!.]/.test(next)) return m;
    if (uref ? /[\wÀ-ỹ.$!:'\]]/.test(prev) : q2 && /[\wÀ-ỹ.]/.test(prev)) return m;
    const on = uref ? home : (q1 ?? q2 ?? '').replace(/''/g, "'");
    const [a, b] = ref.split(':').map(refPart), ps = b ? [a, b] : [a], R = mv.rect;
    const inside = same(on, mv.sheet) && ps.every((p) => p.r !== undefined && p.c !== undefined && p.r >= R.r0 && p.r <= R.r1 && p.c >= R.c0 && p.c <= R.c1);
    const now = inside ? mv.to : on;
    const txt = inside ? ps.map((p) => partText({ ...p, r: p.r! + mv.dr, c: p.c! + mv.dc })).join(':') : ref;
    if (uref) return (same(now, homeAfter) ? '' : q(now)) + txt;
    return (same(now, on) ? m.slice(0, m.length - ref.length) : q(now)) + txt;
  });
}

/** Giới hạn lưới của Excel (hàng, cột) */
export const XL_ROWS = 1048576, XL_COLS = 16384;
/** Một thao tác chèn/xóa trên trang `sheet`: trục, vị trí, số hàng/cột (âm = xóa);
 *  band = [đầu, cuối] trên trục kia khi chỉ dịch một phần (Chèn ô… dịch xuống/sang phải, Xóa ô… dịch lên/sang trái) */
/** del: danh sách hàng (cột) bị xóa, tăng dần, khi chúng không liền nhau (xóa hàng đang hiện của vùng lọc, chọn nhiều vùng) */
/** ins: vị trí CUỐI (sau khi chèn xong), tăng dần, của các hàng (cột) chèn mới ở nhiều chỗ trong một lần (Tổng phụ) */
export type RefShift = { sheet: string; axis: 'row' | 'col'; at: number; delta: number; band?: [number, number]; del?: number[]; ins?: number[] };
const REF_ONE = String.raw`\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+`;
const SHIFT_RX = new RegExp(String.raw`"(?:[^"]|"")*"|\[(?:[^[\]]|\[[^[\]]*\])*\]|(?:'((?:[^']|'')+)'|([A-Za-zÀ-ỹ_][\wÀ-ỹ.]*))!(${REF_ONE})|(${REF_ONE})`, 'g');
type RefPart = { c?: number; r?: number; ac: string; ar: string };
function refPart(s: string): RefPart {
  const m = /^(\$?)([A-Z]{0,3})(\$?)(\d*)$/.exec(s)!;
  return { ac: m[2] ? m[1] : '', c: m[2] ? colIndex(m[2]) : undefined, ar: m[4] ? (m[2] ? m[3] : m[1]) : '', r: m[4] ? +m[4] - 1 : undefined };
}
const partText = (p: RefPart) => (p.c !== undefined ? p.ac + colName(p.c) : '') + (p.r !== undefined ? p.ar + (p.r + 1) : '');
function colIndex(l: string): number { let n = 0; for (const ch of l) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
/** số hàng bị xóa nằm trước hàng x (danh sách tăng dần) */
export function delBefore(del: number[], x: number): number { let a = 0, b = del.length; while (a < b) { const m = (a + b) >> 1; if (del[m] < x) a = m + 1; else b = m; } return a; }
/** vị trí mới của hàng x sau khi chèn các hàng `ins` (vị trí cuối, tăng dần) – như chèn lần lượt từ trên xuống */
export function insMap(ins: number[], x: number): number { let a = 0, b = ins.length; while (a < b) { const m = (a + b) >> 1; if (ins[m] - m <= x) a = m + 1; else b = m; } return x + a; }
/** Khoảng [lo, hi] trên trục bị chèn/xóa → khoảng mới như Excel (chèn ở giữa → dài thêm, xóa một phần → ngắn lại); null = #REF! */
export function shiftSpan(lo: number, hi: number, at: number, delta: number, max: number, del?: number[], ins?: number[]): [number, number] | null {
  if (ins) { lo = insMap(ins, lo); return lo >= max ? null : [lo, Math.min(insMap(ins, hi), max - 1)]; }
  if (del) {
    let i = delBefore(del, lo); while (lo <= hi && del[i] === lo) { lo++; i++; }
    return lo > hi ? null : [lo - i, hi - delBefore(del, hi + 1)];
  }
  if (delta > 0) {
    if (lo >= at) { lo += delta; hi += delta; } else if (hi >= at) hi += delta;
    if (lo >= max) return null;
    return [lo, Math.min(hi, max - 1)];
  }
  const d = -delta, end = at + d - 1;
  if (hi < at) return [lo, hi];
  if (lo > end) return [lo - d, hi - d];
  if (lo >= at && hi <= end) return null;
  return [lo < at ? lo : at, hi > end ? hi - d : at - 1];
}
function shiftOneRef(ref: string, op: RefShift): string | null {
  const parts = ref.split(':');
  const pa = refPart(parts[0]), pb = parts[1] ? refPart(parts[1]) : pa;
  const row = op.axis === 'row';
  const lo = row ? pa.r : pa.c, hi = row ? pb.r : pb.c;
  if (lo === undefined || hi === undefined) return ref; // cả cột khi chèn hàng (hoặc cả hàng khi chèn cột): không đổi
  if (op.band) {
    // dịch một phần: chỉ tham chiếu nằm trọn trong dải cột (hàng) bị dịch mới đổi – như Excel
    const x0 = row ? pa.c : pa.r, x1 = row ? pb.c : pb.r;
    if (x0 === undefined || x1 === undefined || Math.min(x0, x1) < op.band[0] || Math.max(x0, x1) > op.band[1]) return ref;
  }
  const sp = shiftSpan(Math.min(lo, hi), Math.max(lo, hi), op.at, op.delta, row ? XL_ROWS : XL_COLS, op.del, op.ins);
  if (!sp) return null;
  const set = (p: RefPart, v: number): RefPart => (row ? { ...p, r: v } : { ...p, c: v });
  if (!parts[1]) return partText(set(pa, sp[0]));
  return partText(set(pa, lo <= hi ? sp[0] : sp[1])) + ':' + partText(set(pb, lo <= hi ? sp[1] : sp[0]));
}
/** Điều chỉnh tham chiếu trong công thức `f` (đặt ở trang `home`) khi chèn/xóa hàng, cột hoặc dịch ô trên trang `op.sheet`:
 *  tham chiếu không ghi tên trang chỉ đổi khi công thức nằm trên chính trang đó; tham chiếu Trang!A1 đổi ở mọi trang;
 *  ô bị xóa → #REF!; vùng bị xóa một phần thì co lại; chèn giữa vùng thì vùng dài thêm (như Excel). */
export function shiftRefs(f: string, home: string, op: RefShift): string {
  if (!f.startsWith('=')) return f;
  const tgt = op.sheet.toLowerCase(), local = home.toLowerCase() === tgt;
  return f.replace(SHIFT_RX, (m: string, q1: string | undefined, q2: string | undefined, qref: string | undefined, uref: string | undefined, off: number, s: string) => {
    const ref = qref ?? uref; if (!ref) return m;
    const prev = off > 0 ? s[off - 1] : '', next = s[off + m.length] ?? '';
    if (/[\w(À-ỹ!.]/.test(next)) return m;
    if (uref) { if (!local || /[\wÀ-ỹ.$!:'\]]/.test(prev)) return m; }
    else { if (q2 && /[\wÀ-ỹ.]/.test(prev)) return m; if ((q1 ?? q2 ?? '').replace(/''/g, "'").toLowerCase() !== tgt) return m; }
    const out = shiftOneRef(ref, op);
    return m.slice(0, m.length - ref.length) + (out ?? '#REF!');
  });
}
/** Tên trang tính viết trong công thức: có dấu cách, ký tự lạ, bắt đầu bằng số hoặc trông như địa chỉ ô thì đặt trong nháy đơn */
export const sheetInFormula = (...n: string[]) => (n.every((x) => /^[A-Za-zÀ-ỹ_][\wÀ-ỹ]*$/.test(x) && !/^([A-Za-z]{1,3}\d+|[rc]\d*|r\d+c\d+|true|false)$/i.test(x)) ? n.join(':') : `'${n.join(':').replace(/'/g, "''")}'`);
/** Đổi tên (hoặc xóa) trang tính trong công thức: `to` nhận một hay hai tên trang (Quý1:Quý4 là hai), trả về tên mới, null = #REF! */
export function mapSheetRefs(f: string, to: (names: string[]) => string[] | null): string {
  if (!f.startsWith('=') || !f.includes('!')) return f;
  // tên vùng viết kèm tên trang ('Kết quả'!Lãi) cũng đổi theo tên trang
  return f.replace(SHEET_RX, (m: string, q1: string | undefined, q2: string | undefined, ref: string | undefined, off: number, s: string) => {
    if (!ref || (q2 !== undefined && /[#\wÀ-ỹ.\]]/.test(s[off - 1] ?? ''))) return m;
    const a = (q1 ?? q2!).replace(/''/g, "'").split(':'), n = to(a);
    return !n ? '#REF!' : n.join(':') === a.join(':') ? m : `${sheetInFormula(...n)}!${ref}`;
  });
}
const SHEET_RX = new RegExp(String.raw`"(?:[^"]|"")*"|\[(?:[^[\]]|\[[^[\]]*\])*\]|(?:'((?:[^']|'')+)'|((?:[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*:)?[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*))!(${REF_ONE}|[A-Za-zÀ-ỹ_][\wÀ-ỹ.]*)`, 'g');
/** shiftRefs cho chuỗi tham chiếu không có dấu = (tên vùng, vùng nguồn biểu đồ, vùng in, công thức xác thực XLSX) */
export const shiftRefText = (t: string, home: string, op: RefShift) => (t ? shiftRefs('=' + t.replace(/^=/, ''), home, op).slice(1) : t);

/** Điều chỉnh tham chiếu khi chèn/xóa hàng hoặc cột trong cùng trang tính */
export function adjustRefs(f: string, axis: 'row' | 'col', at: number, delta: number): string {
  if (!f.startsWith('=')) return f;
  return f.split(/(\[(?:[^[\]]|\[[^[\]]*\])*\]|'(?:[^']|'')*'!?|"[^"]*")/).map((seg, i) => (i % 2 ? seg : seg.replace(/(^|[^!A-Za-z\wÀ-ỹ])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(\wÀ-ỹ])/g, (m, pre: string, ac: string, col: string, ar: string, row: string) => {
    const p = parseAddr(col + row);
    if (!p) return m;
    let [r, c] = p;
    if (axis === 'row' && r >= at) { if (delta < 0 && r < at - delta) return pre + '#REF!'; r += delta; }
    if (axis === 'col' && c >= at) { if (delta < 0 && c < at - delta) return pre + '#REF!'; c += delta; }
    return pre + ac + colName(c) + ar + (r + 1);
  }))).join('');
}
