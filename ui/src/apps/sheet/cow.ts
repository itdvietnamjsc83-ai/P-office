/* Sao chép khi ghi (copy-on-write) cho sổ tính.
   Trước đây mỗi lần sửa một ô, Sheet sao sâu (structuredClone) cả sổ – sổ ~200.000 ô mất nửa giây mỗi lần gõ.
   cowEdit đưa cho thao tác sửa một "sổ mới" mà:
   - chỉ trang tính được đọc qua b[i] mới được sao: thuộc tính nhỏ (độ rộng cột, thiết lập trang, vùng trộn…) sao sâu,
     còn bảng ô chỉ sao nông;
   - mỗi ô chỉ được sao sâu khi được đọc ra (để sửa) hoặc được gán mới.
   Trang và ô không bị đụng tới dùng chung với bản cũ và không bao giờ bị sửa tại chỗ, nên Hoàn tác vẫn giữ đúng trạng thái cũ.
   Ô không đổi giữ nguyên đối tượng → so sánh nhanh bằng đối tượng (diffCells) để tính lại công thức từng phần. */
import { followSize } from './objs';
import { deriveExtent, type Cell, type SheetData } from './model';

type Cells = Record<string, Cell>;
const own = Object.prototype.hasOwnProperty;
/** Sao sâu một ô. Ô chỉ gồm chữ, số, mảng và đối tượng thường nên tự sao nhanh gấp nhiều lần structuredClone (định dạng 200.000 ô một lượt);
    gặp kiểu khác (Date, mảng byte…) thì vẫn dùng structuredClone. */
export function cloneCell<T>(v: T): T {
  if (v === null || typeof v !== 'object') return v;
  if (Array.isArray(v)) return v.map(cloneCell) as unknown as T;
  if (Object.getPrototypeOf(v) !== Object.prototype) return structuredClone(v);
  const o: Record<string, unknown> = {};
  for (const k of Object.keys(v)) { const x = (v as Record<string, unknown>)[k]; o[k] = x !== null && typeof x === 'object' ? cloneCell(x) : x; }
  return o as T;
}
/** bảng ô mới → bảng ô gốc và các ô đã được đọc/ghi/xóa (có thể đã đổi) – để khỏi so cả bảng ô */
const TOUCHED = new WeakMap<object, { from: Cells; keys: string[] }>();

export function cowEdit(book: SheetData[], mut: (b: SheetData[]) => SheetData[]): SheetData[] {
  const arr = book.slice();
  const orig = new Set<SheetData>(book);
  const born = new Map<SheetData, SheetData>(); // bản sao → bản gốc
  const targets = new Map<object, Cells>(); // proxy bảng ô → bảng ô thật
  const touched = new Map<Cells, { from: Cells; fresh: Set<string> }>();
  const cowCells = (src: Cells): Cells => {
    const t: Cells = {};
    for (const k in src) t[k] = src[k]; // nhanh hơn { ...src } khoảng 40% với bảng vài triệu ô
    const fresh = new Set<string>();
    touched.set(t, { from: src, fresh });
    const p = new Proxy(t, {
      get(o, k, r) {
        if (typeof k === 'string' && !fresh.has(k) && own.call(o, k)) {
          const v = o[k];
          fresh.add(k);
          if (v && typeof v === 'object') { const c = cloneCell(v); o[k] = c; return c; }
        }
        return Reflect.get(o, k, r);
      },
      set(o, k, v) { if (typeof k === 'string') fresh.add(k); return Reflect.set(o, k, v); },
      deleteProperty(o, k) { if (typeof k === 'string') fresh.add(k); return Reflect.deleteProperty(o, k); },
      defineProperty(o, k, d) { if (typeof k === 'string') fresh.add(k); return Reflect.defineProperty(o, k, d); },
    });
    targets.set(p, t);
    return p;
  };
  const copySheet = (s: SheetData): SheetData => {
    const c: Record<string, unknown> = {};
    for (const k of Object.keys(s)) {
      const v = (s as unknown as Record<string, unknown>)[k];
      c[k] = k === 'cells' ? cowCells(v as Cells) : v && typeof v === 'object' ? structuredClone(v) : v;
    }
    return c as unknown as SheetData;
  };
  const proxy = new Proxy(arr, {
    get(o, k, r) {
      if (typeof k === 'string' && k.length < 10 && /^\d+$/.test(k)) {
        const s = o[+k];
        if (s && orig.has(s)) { const c = copySheet(s); o[+k] = c; born.set(c, s); orig.delete(s); return c; }
        return s;
      }
      return Reflect.get(o, k, r);
    },
  });
  const out = mut(proxy);
  const res = out === proxy ? arr : out;
  for (const s of res) { const s0 = s && born.get(s); if (s0) followSize(s0, s); }
  touched.forEach(({ from, fresh }, t) => { const keys = [...fresh]; TOUCHED.set(t, { from, keys }); deriveExtent(from, t, keys); });
  // gỡ lớp proxy của bảng ô trước khi đưa vào trạng thái
  return res.map((s) => { const t = s && targets.get(s.cells); return t ? { ...s, cells: t } : s; });
}

/** Các ô có thể đã đổi giữa hai bảng ô khi bảng mới do cowEdit tạo từ đúng bảng cũ; không biết thì null */
export function touchedKeys(o: Cells, n: Cells): string[] | null {
  const t = TOUCHED.get(n);
  return t && t.from === o ? t.keys : null;
}

const NOTED = new WeakMap<object, string[]>();
/** Các ô có nhận xét hoặc ghi chú; bảng mới do cowEdit tạo thì suy từ bảng cũ, khỏi duyệt lại mọi ô sau mỗi lần sửa */
export function notedCells(cells: Cells): string[] {
  const hit = NOTED.get(cells); if (hit) return hit;
  const has = (k: string) => !!(cells[k]?.cmt || cells[k]?.note);
  const t = TOUCHED.get(cells), base = t && NOTED.get(t.from);
  let out: string[];
  if (t && base) { const old = new Set(base); const ch = t.keys.filter((k) => has(k) !== old.has(k)); out = ch.length ? [...base.filter(has), ...ch.filter(has)] : base; }
  else { out = []; for (const k in cells) if (cells[k].cmt || cells[k].note) out.push(k); }
  NOTED.set(cells, out);
  return out;
}

/** Các ô đổi nội dung (giá trị/công thức) giữa hai bảng ô – khóa "trang!A1". Ô không đổi đối tượng được bỏ qua ngay. */
export function diffCells(o: Cells, n: Cells, si: number, out: string[]) {
  const keys = touchedKeys(o, n);
  if (keys) { for (const k of keys) { const x = n[k], y = o[k]; if (x !== y && ((x?.v ?? '') !== (y?.v ?? '') || x?.cv !== y?.cv)) out.push(si + '!' + k); } return; }
  for (const k in n) { const x = n[k], y = o[k]; if (x !== y && ((x?.v ?? '') !== (y?.v ?? '') || x?.cv !== y?.cv)) out.push(si + '!' + k); }
  for (const k in o) if (!own.call(n, k) && (o[k]?.v ?? '') !== '') out.push(si + '!' + k);
}
