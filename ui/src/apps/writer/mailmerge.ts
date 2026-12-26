/* Trộn thư (tab Thư tín) như Word cho Windows:
   - nguồn dữ liệu: trang tính XLSX, tệp CSV hoặc danh sách tự nhập (Nhập danh sách mới…);
   - trường trộn: <span class="fld mf" data-mf="Tên"> hiện «Tên»; ghi DOCX thành MERGEFIELD (Word đọc được);
   - Sửa danh sách người nhận: hộp kiểm từng người, lọc (tối đa 3 điều kiện Và/Hoặc), sắp xếp, tìm trùng lặp;
   - Xem trước kết quả: trường hiện giá trị của bản ghi đang xem (không thành bước Hoàn tác, không ghi vào tệp);
   - Hoàn tất và trộn: Thư = mỗi bản ghi một section (Ngắt section – Trang tiếp theo), Thư mục = nối liền nhau. */
import { readXlsx } from '../sheet/xlsx';
import { colName, display, type Book } from '../formula';

export type MMType = 'letters' | 'directory';
export type MMData = {
  /** tên nguồn dữ liệu (tên tệp, hoặc "Danh sách mới") */
  src: string;
  /** trang tính đã chọn (XLSX) */
  table?: string;
  fields: string[];
  rows: string[][];
  /** danh sách tự nhập – sửa được (Sửa… trong hộp Người nhận thư trộn) */
  typed?: boolean;
};
export type MMCmp = 'eq' | 'ne' | 'lt' | 'gt' | 'le' | 'ge' | 'empty' | 'notempty' | 'contains' | 'notcontains';
export const MM_CMPS: [MMCmp, string][] = [
  ['eq', 'Bằng'], ['ne', 'Không bằng'], ['lt', 'Nhỏ hơn'], ['gt', 'Lớn hơn'], ['le', 'Nhỏ hơn hoặc bằng'], ['ge', 'Lớn hơn hoặc bằng'],
  ['empty', 'Trống'], ['notempty', 'Không trống'], ['contains', 'Chứa'], ['notcontains', 'Không chứa'],
];
export type MMCond = { join: 'and' | 'or'; field: string; cmp: MMCmp; value: string };
export type MMSort = { field: string; desc: boolean };
export type MMState = {
  type: MMType;
  data: MMData | null;
  /** người nhận bị bỏ chọn (chỉ số hàng trong data.rows) */
  off: number[];
  filter: MMCond[];
  sort: MMSort[];
  /** bản ghi đang xem: vị trí trong danh sách đang trộn (activeRows) */
  rec: number;
  preview: boolean;
  /** Tô sáng trường trộn */
  hl: boolean;
};
export const MM_EMPTY: MMState = { type: 'letters', data: null, off: [], filter: [], sort: [], rec: 0, preview: false, hl: false };

/** Cột mặc định của Nhập danh sách mới (Word: Title, First Name, Last Name, Company, Address…) – theo cách ghi địa chỉ Việt Nam */
export const NEW_LIST_COLS = ['Danh xưng', 'Họ và tên', 'Chức vụ', 'Cơ quan', 'Địa chỉ', 'Điện thoại', 'Thư điện tử'];

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** Tên trường như Word: dấu cách → gạch dưới, bỏ ký tự không dùng được trong mã trường, tối đa 40 ký tự, không trùng */
export function fieldNames(heads: string[]): string[] {
  const used = new Set<string>();
  return heads.map((h, i) => {
    let s = (h ?? '').trim().replace(/\s+/g, '_').replace(/["«»\\{}]/g, '').slice(0, 40) || `F${i + 1}`;
    if (used.has(s.toLowerCase())) { let k = 2; while (used.has(`${s}${k}`.toLowerCase())) k++; s = `${s}${k}`; }
    used.add(s.toLowerCase());
    return s;
  });
}

/** Đọc CSV: dò dấu phân cách (, ; Tab), ngoặc kép, xuống dòng trong ô */
export function parseCsv(text: string): string[][] {
  const t = text.replace(/^\uFEFF/, '');
  const first = t.split(/\r?\n/, 1)[0] ?? '';
  const count = (ch: string) => first.split(ch).length - 1;
  const sep = [',', ';', '\t'].sort((a, b) => count(b) - count(a))[0];
  const rows: string[][] = [];
  let row: string[] = [], cell = '', q = false;
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (q) {
      if (ch === '"') { if (t[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += ch;
    } else if (ch === '"' && cell === '') q = true;
    else if (ch === sep) { row.push(cell); cell = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && t[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
    else cell += ch;
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
  return rows;
}
/** Giải mã tệp văn bản: UTF-8 (có/không BOM), không hợp lệ thì theo bảng mã Windows tiếng Việt */
export function decodeText(buf: ArrayBuffer): string {
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch { return new TextDecoder('windows-1258').decode(buf); }
}
export function toCsv(d: { fields: string[]; rows: string[][] }): string {
  const c = (s: string) => (/[",;\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s);
  return '\uFEFF' + [d.fields, ...d.rows].map((r) => r.map((x) => c(x ?? '')).join(',')).join('\r\n') + '\r\n';
}

/** Lưới ô → nguồn dữ liệu. header = hàng đầu tiên chứa tiêu đề cột (không thì F1, F2… như Word). Bỏ hàng trống hoàn toàn. */
export function dataFromGrid(src: string, grid: string[][], header: boolean, table?: string): MMData {
  const width = Math.max(0, ...grid.map((r) => r.length));
  const pad = (r: string[]) => Array.from({ length: width }, (_, i) => (r[i] ?? '').trim());
  const body = (header ? grid.slice(1) : grid).map(pad).filter((r) => r.some((x) => x !== ''));
  const heads = header && grid.length ? pad(grid[0]) : Array.from({ length: width }, (_, i) => `F${i + 1}`);
  return { src, table, fields: fieldNames(heads), rows: body };
}

/** Các trang tính của sổ XLSX dưới dạng lưới chữ đã định dạng (như hiện trên ô: số, ngày, tiền theo định dạng ô) */
export async function xlsxTables(buf: ArrayBuffer): Promise<{ name: string; grid: string[][] }[]> {
  const f = await readXlsx(buf);
  const book: Book = {
    names: f.book.map((s) => s.name),
    isArray: (si, a) => !!f.book[si]?.cells[a]?.arr, raw: (si, a) => f.book[si]?.cells[a]?.v ?? '',
    cached: (si, a) => f.book[si]?.cells[a]?.cv,
    defs: f.names,
  };
  return f.book.filter((s) => !s.veryHidden).map((s) => {
    const si = f.book.indexOf(s);
    let r1 = -1, c1 = -1;
    for (const a of Object.keys(s.cells)) {
      if ((s.cells[a]?.v ?? '') === '') continue;
      const m = /^([A-Z]+)(\d+)$/.exec(a); if (!m) continue;
      let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64;
      r1 = Math.max(r1, +m[2] - 1); c1 = Math.max(c1, c - 1);
    }
    const grid: string[][] = [];
    for (let r = 0; r <= r1; r++) {
      const row: string[] = [];
      for (let c = 0; c <= c1; c++) { const a = colName(c) + (r + 1); row.push(s.cells[a]?.v ? display(book, si, a, s.cells[a]?.s?.fmt).text : ''); }
      grid.push(row);
    }
    return { name: s.name, grid };
  });
}

const num = (s: string): number | null => {
  const t = s.trim().replace(/\s|₫|đ|VND|%/gi, '');
  if (!t) return null;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) return +t.replace(/\./g, '').replace(',', '.');
  if (/^-?\d+(,\d+)?$/.test(t)) return +t.replace(',', '.');
  if (/^-?\d+(\.\d+)?$/.test(t)) return +t;
  return null;
};
const cmpVal = (a: string, b: string) => { const x = num(a), y = num(b); return x !== null && y !== null ? x - y : a.localeCompare(b, 'vi', { sensitivity: 'base' }); };
export function testCond(v: string, c: MMCond): boolean {
  const lv = v.toLocaleLowerCase('vi'), lc = c.value.toLocaleLowerCase('vi');
  switch (c.cmp) {
    case 'empty': return v.trim() === '';
    case 'notempty': return v.trim() !== '';
    case 'contains': return lv.includes(lc);
    case 'notcontains': return !lv.includes(lc);
    case 'eq': return cmpVal(v, c.value) === 0;
    case 'ne': return cmpVal(v, c.value) !== 0;
    case 'lt': return cmpVal(v, c.value) < 0;
    case 'gt': return cmpVal(v, c.value) > 0;
    case 'le': return cmpVal(v, c.value) <= 0;
    case 'ge': return cmpVal(v, c.value) >= 0;
  }
}
/** Lọc như Word: các điều kiện Và gộp trước, Hoặc tách nhóm */
export function passFilter(d: MMData, row: string[], conds: MMCond[]): boolean {
  const cs = conds.filter((c) => c.field && d.fields.includes(c.field));
  if (!cs.length) return true;
  let any = false, cur = true;
  cs.forEach((c, i) => {
    if (i > 0 && c.join === 'or') { any = any || cur; cur = true; }
    cur = cur && testCond(row[d.fields.indexOf(c.field)] ?? '', c);
  });
  return any || cur;
}
/** Thứ tự hàng sau lọc + sắp xếp (gồm cả người bị bỏ chọn – hộp Người nhận thư trộn vẫn hiện họ) */
export function viewRows(st: Pick<MMState, 'data' | 'filter' | 'sort'>): number[] {
  const d = st.data; if (!d) return [];
  const idx = d.rows.map((_, i) => i).filter((i) => passFilter(d, d.rows[i], st.filter));
  const keys = st.sort.filter((s) => d.fields.includes(s.field));
  if (keys.length) idx.sort((a, b) => { for (const k of keys) { const j = d.fields.indexOf(k.field); const r = cmpVal(d.rows[a][j] ?? '', d.rows[b][j] ?? ''); if (r) return k.desc ? -r : r; } return a - b; });
  return idx;
}
/** Danh sách sẽ trộn: đã lọc, sắp xếp, bỏ người bị bỏ chọn */
export function activeRows(st: MMState): number[] { const off = new Set(st.off); return viewRows(st).filter((i) => !off.has(i)); }
export const valueOf = (d: MMData, row: number, field: string) => { const j = d.fields.indexOf(field); return j < 0 ? '' : d.rows[row]?.[j] ?? ''; };

/** Hàng trùng lặp (mọi trường giống nhau, không phân biệt hoa thường/dấu cách thừa) */
export function duplicateRows(d: MMData): number[] {
  const key = (r: string[]) => r.map((x) => x.trim().toLocaleLowerCase('vi')).join('\u0001');
  const cnt = new Map<string, number>();
  d.rows.forEach((r) => cnt.set(key(r), (cnt.get(key(r)) ?? 0) + 1));
  return d.rows.map((_, i) => i).filter((i) => (cnt.get(key(d.rows[i])) ?? 0) > 1);
}

export const mfHtml = (name: string) => `<span class="fld mf" data-mf="${esc(name)}" contenteditable="false">«${esc(name)}»</span>`;
/** Mã trường DOCX: MERGEFIELD Ten \* MERGEFORMAT (tên có dấu cách thì đặt trong ngoặc kép) */
export const mfInstr = (name: string) => ` MERGEFIELD ${/\s/.test(name) ? `"${name}"` : name} \\* MERGEFORMAT `;
/** Đọc tên trường từ mã MERGEFIELD */
export function mfFromInstr(instr: string): string | null {
  const m = /^\s*MERGEFIELD\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(instr);
  return m ? (m[1] ?? m[2]) : null;
}
/** Các trường trộn trong tài liệu (theo thứ tự, không lặp) */
export function docFields(root: ParentNode | null): string[] {
  const out: string[] = [];
  root?.querySelectorAll<HTMLElement>('.mf[data-mf]').forEach((e) => { const n = e.dataset.mf!; if (!out.includes(n)) out.push(n); });
  return out;
}
/** Đặt chữ cho trường; ô nhiều dòng (Alt+Enter) xuống dòng đúng như lúc trộn */
function putField(e: HTMLElement, v: string) {
  const lines = v.split(/\r?\n/);
  if (lines.length < 2) { e.textContent = v; return; }
  e.replaceChildren(...lines.flatMap((l, i) => [...(i ? [e.ownerDocument.createElement('br')] : []), e.ownerDocument.createTextNode(l)]));
}
/** Xem trước: trường hiện giá trị bản ghi; null = trả lại «Tên». Không phải bước Hoàn tác (history chuẩn hóa lại «Tên»). */
export function applyPreview(root: ParentNode | null, d: MMData | null, row: number | null): boolean {
  let changed = false;
  root?.querySelectorAll<HTMLElement>('.mf[data-mf]').forEach((e) => {
    const n = e.dataset.mf!;
    const want = d && row !== null ? (d.fields.includes(n) ? valueOf(d, row, n) : `«${n}»`) : `«${n}»`;
    if (e.dataset.mfv !== undefined ? e.dataset.mfv !== want || !e.classList.contains('mf-pv') : e.textContent !== want) { putField(e, want); if (/\n/.test(want)) e.dataset.mfv = want; else delete e.dataset.mfv; changed = true; }
    e.classList.toggle('mf-pv', !!(d && row !== null));
  });
  return changed;
}
/** Chuẩn hóa trường trộn về «Tên» (bản chụp Hoàn tác, lưu tệp) */
export function normalizeFields(root: ParentNode): void {
  root.querySelectorAll<HTMLElement>('.mf[data-mf]').forEach((e) => { const t = `«${e.dataset.mf}»`; if (e.textContent !== t) e.textContent = t; delete e.dataset.mfv; e.classList.remove('mf-pv'); });
}

/* Trường trộn trong đầu/chân trang: nội dung ô là HTML gọn + mã {…}, trường trộn ghi {MF:Tên} */
export const HF_TOK = /(\{(?:PAGE|PAGES|DATE|TITLE|MF:[^{}]+)\})/;
const HF_MF = /\{MF:([^{}]+)\}/g;
const unesc = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
export const mfTok = (name: string) => `{MF:${esc(name)}}`;
export const mfOfTok = (tok: string): string | null => { const m = /^\{MF:([^{}]+)\}$/.exec(tok); return m ? unesc(m[1]) : null; };
/** các trường trộn trong chuỗi đầu/chân trang (JSON hay HTML) */
export const hfFields = (json: string): string[] => Array.from(new Set(Array.from(json.matchAll(HF_MF), (m) => unesc(m[1]))));
/** thay trường trộn trong dữ liệu đầu/chân trang bằng giá trị của một bản ghi */
export const mergeHf = <T>(o: T, d: MMData, row: number): T => {
  const walk = (x: unknown): unknown => (typeof x === 'string' ? x.replace(HF_MF, (_m, n: string) => esc(valueOf(d, row, unesc(n))).replace(/\r?\n/g, '<br>')) : Array.isArray(x) ? x.map(walk) : x && typeof x === 'object' ? Object.fromEntries(Object.entries(x).map(([k, v]) => [k, walk(v)])) : x);
  return walk(o) as T;
};
const SEC_BRK = '<div class="brk" data-brk="sec-next" contenteditable="false"><span>Ngắt section</span></div>';
/** Nội dung tài liệu đã trộn: thay trường bằng giá trị (giữ định dạng chữ của trường), Thư = ngắt section giữa các bản ghi.
    secHf: đầu/chân trang của section ngay trước dấu ngắt (mỗi người nhận một nội dung khi đầu trang có trường trộn).
    Trộn từng đợt và nhường luồng cho giao diện; onStep(số đã trộn) trả về false = người dùng hủy → null */
export async function mergedHtml(html: string, d: MMData, rows: number[], type: MMType, o: { secHf?: (row: number) => string | null; onStep?: (done: number) => boolean } = {}): Promise<string | null> {
  const doc = new DOMParser().parseFromString(`<!doctype html><body>${html}</body>`, 'text/html');
  const tpl = doc.body;
  normalizeFields(tpl);
  const hfBrk = Array.from(tpl.querySelectorAll('.brk[data-hf]')).some((e) => hfFields(e.getAttribute('data-hf')!).length);
  const out: string[] = [];
  let t0 = performance.now();
  for (let k = 0; k < rows.length; k++) {
    const row = rows[k];
    const c = tpl.cloneNode(true) as HTMLElement;
    c.querySelectorAll<HTMLElement>('.mf[data-mf]').forEach((e) => {
      const v = valueOf(d, row, e.dataset.mf!);
      const lines = v.split(/\r?\n/);
      const frag = doc.createDocumentFragment();
      lines.forEach((l, i) => { if (i) frag.appendChild(doc.createElement('br')); if (l) frag.appendChild(doc.createTextNode(l)); });
      const st = e.getAttribute('style');
      if (st) { const s = doc.createElement('span'); s.setAttribute('style', st); s.appendChild(frag); e.replaceWith(s); } else e.replaceWith(frag);
    });
    if (hfBrk) c.querySelectorAll('.brk[data-hf]').forEach((e) => { try { e.setAttribute('data-hf', JSON.stringify(mergeHf(JSON.parse(e.getAttribute('data-hf')!), d, row))); } catch { /* dữ liệu section hỏng: giữ nguyên */ } });
    // mã định danh (dấu trang, đề mục) không được trùng giữa các bản ghi
    if (k > 0) c.querySelectorAll('[id]').forEach((e) => { e.id = `${e.id}_${k + 1}`; });
    if (k && type === 'letters') { const h = o.secHf?.(rows[k - 1]); out.push(h ? SEC_BRK.replace(' contenteditable', () => ` data-hf="${esc(h)}" contenteditable`) : SEC_BRK); }
    out.push(c.innerHTML);
    if (performance.now() - t0 > 40) { if (o.onStep && !o.onStep(k + 1)) return null; await new Promise((r) => setTimeout(r)); t0 = performance.now(); }
  }
  return out.join('');
}
