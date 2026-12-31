/* Liên kết giữa các sổ (31/12/2026, S92): công thức trỏ sang ô của tệp khác như Excel – ='[Don gia.xlsx]Bang'!B4.
   Trong ô, sổ ngoài được ghi bằng số thứ tự như tệp XLSX ('[n]Trang'!A1); lúc hiện và lúc gõ thì đổi qua lại với tên tệp.
   Sổ nguồn đang mở (tab khác, cửa sổ khác) gửi giá trị sang ngay khi nó đổi; đóng rồi thì dùng giá trị nhận lần cuối, lưu kèm trong tệp. */
import type { RefShift } from '../formula';
import type { ExtVal } from './xlsx';

/** một sổ ngoài; vị trí trong danh sách + 1 = số [n] trong công thức */
export interface ExtBook {
  /** tên tệp nguồn */ name: string; /** đường dẫn ghi trong tệp (hoặc nơi đã mở sổ nguồn) */ target?: string; /** mã liên kết trong tệp gốc: phần đó giữ nguyên khi lưu */ rid?: string;
  sheets: string[]; /** mã sổ đang mở ở tab, cửa sổ nào đó */ live?: string; /** người dùng đã ngắt: không còn công thức nào dùng */ gone?: boolean; /** giá trị đã đổi so với bản trong tệp gốc: ghi lại */ fresh?: boolean;
}
export type ExtVals = Record<string, Record<string, ExtVal>>;
export type Rng = [number, number, number, number];
const low = (s: string) => s.toLowerCase(), stem = (s: string) => low(s).replace(/\.(xlsx|xlsm|xls|xltx|csv)$/, '');
export const sameBook = (a: string, b: string) => low(a) === low(b) || stem(a) === stem(b);
export const vkey = (n: number, sheet: string) => low(`[${n}]${sheet}`);
export const baseOf = (t: string) => { let s = t.replace(/^file:\/*/i, ''); try { s = decodeURIComponent(s); } catch { /* tên có dấu % thật */ } return s.split(/[\\/]/).pop() ?? s; };

/** đổi từng đoạn ngoài chuỗi "…" */
const outside = (f: string, fn: (p: string) => string) => (f.includes('[') ? f.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : fn(p))).join('') : f);
const QUOTED = /'((?:[^']|'')*)\[((?:[^'\]]|'')+)\]((?:[^'[\]]|'')+)'!/g, BARE = /(?<![\w\])'À-ỹ])\[([^[\]'!"#@,;]+)\]([A-Za-zÀ-ỹ_0-9][\wÀ-ỹ.]*(?::[A-Za-zÀ-ỹ_0-9][\wÀ-ỹ.]*)?)!/g;
/** '[1]Trang'!A1 → '[Tệp.xlsx]Trang'!A1 để người dùng đọc, sửa */
export const extShow = (v: string, list: ExtBook[]): string => (list.length && v.startsWith('=') ? outside(v, (p) => p.replace(QUOTED, (m, _d, n: string, s: string) => { const b = /^\d+$/.test(n) ? list[+n - 1] : undefined; return b ? `'[${b.name.replace(/'/g, "''")}]${s}'!` : m; })) : v);
/** chữ người dùng gõ → dạng lưu; find: số của sổ tên đó, 0 = chính sổ này */
export const extHide = (v: string, find: (name: string, path?: string) => number): string => {
  if (!v.startsWith('=')) return v;
  const q = (dir: string, n: string, s: string) => { const k = find(n.replace(/''/g, "'"), dir.replace(/''/g, "'") || undefined); return k ? `'[${k}]${s}'!` : `'${s}'!`; };
  return outside(v, (p) => p.replace(QUOTED, (_m, d: string, n: string, s: string) => q(d, n, s)).replace(BARE, (_m, n: string, s: string) => q('', n, s)));
};
/** tham chiếu đưa vào công thức khi bấm sang ô của sổ khác (cố định $ như Excel) */
export const extRefText = (book: string, sheet: string, a: string, b: string): string => {
  const abs = (x: string) => x.replace(/([A-Z]+)(\d+)/, '$$$1$$$2'), q = `[${book}]${sheet}`;
  return `${/^[\wÀ-ỹ.[\]]+$/.test(q) && !/^\d/.test(sheet) ? q : `'${q.replace(/'/g, "''")}'`}!${abs(a)}${a === b ? '' : ':' + abs(b)}`;
};

const REF = /'\[(\d+)\]((?:[^']|'')+)'!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)/gi;
const col = (s: string) => { let c = 0; for (const ch of s.toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64; return c - 1; };
export const MAXR = 1048575, MAXC = 16383;
const rng = (t: string): Rng => {
  const [a, b = a] = t.replace(/\$/g, '').split(':'), P = (x: string) => /^([A-Za-z]*)(\d*)$/.exec(x)!, p = P(a), q = P(b);
  const r0 = p[2] ? +p[2] - 1 : 0, r1 = q[2] ? +q[2] - 1 : MAXR, c0 = p[1] ? col(p[1]) : 0, c1 = q[1] ? col(q[1]) : MAXC;
  return [Math.min(r0, r1), Math.min(c0, c1), Math.max(r0, r1), Math.max(c0, c1)];
};
/** các vùng của sổ ngoài mà các công thức cần: số sổ → tên trang (chữ thường) → vùng */
export function wantOf(formulas: Iterable<string>): Map<number, Record<string, Rng[]>> {
  const out = new Map<number, Record<string, Rng[]>>(), seen = new Set<string>();
  for (const f of formulas) {
    if (!f.includes("'[")) continue;
    for (const m of f.matchAll(REF)) {
      const n = +m[1], k = low(m[2].replace(/''/g, "'")), key = `${n}|${k}|${m[3]}`; if (seen.has(key)) continue; seen.add(key);
      let w = out.get(n); if (!w) out.set(n, (w = {}));
      for (const s of k.includes(':') ? k.split(':') : [k]) (w[s] ??= []).push(rng(m[3]));
    }
  }
  return out;
}
/** công thức còn dùng sổ ngoài số n */
export const usesExt = (f: string, n: number) => f.startsWith('=') && f.includes(`'[${n}]`);

/* ---------- trao đổi giữa các sổ đang mở ---------- */
export interface Src { name: string; path?: string; sheets: string[]; /** giá trị các ô có nội dung trong các vùng */ read: (want: Record<string, Rng[]>) => ExtVals }
export interface Point { /** sổ đang gõ công thức */ id: string; win: string; name: string; text: string; /** con trỏ đang ở chỗ nhận được tham chiếu */ ready: boolean }
export type Key = { k: 'type'; ch: string } | { k: 'back' } | { k: 'enter' } | { k: 'esc' };
type Msg = { t: 'who' } | { t: 'open'; id: string; name: string; path?: string; sheets: string[] } | { t: 'gone'; id: string }
  | { t: 'want'; to: string; from: string; want: Record<string, Rng[]> | null } | { t: 'vals'; to: string; id: string; name: string; path?: string; sheets: string[]; vals: ExtVals }
  | { t: 'pt'; p: Point | null; id: string } | { t: 'pick'; to: string; book: string; sheet: string; a: string; b: string } | { t: 'key'; to: string; key: Key } | { t: 'edit'; to: string; id: string; e: SrcEdit };
/** sổ nguồn chèn, xóa hàng cột, đổi tên trang: công thức ở sổ đang lấy phải trỏ theo như Excel */
export type SrcEdit = { sheet: string; op: Omit<RefShift, 'sheet'> } | { sheet: string; name: string };
export interface LinkEvents {
  edit: (id: string, e: SrcEdit) => void;
  /** một sổ vừa mở, vừa đổi tên */ open: (id: string, name: string, path: string | undefined, sheets: string[]) => void; gone: (id: string) => void;
  vals: (id: string, name: string, path: string | undefined, sheets: string[], vals: ExtVals) => void;
  point: (p: Point | null) => void; pick: (book: string, sheet: string, a: string, b: string) => void; key: (k: Key) => void;
}
export const WIN = Math.random().toString(36).slice(2);
const BC = typeof BroadcastChannel === 'undefined' ? null : BroadcastChannel;
// hai đầu riêng: đầu nhận cũng nghe được tin gửi từ chính cửa sổ này nên hai tab trong một cửa sổ nối với nhau y như hai cửa sổ
const tx = BC && new BC('poffice-links'), rx = BC && new BC('poffice-links');
const send = (m: Msg) => { try { tx?.postMessage(m); } catch (e) { console.error(e); } };
const books = new Map<string, { src: () => Src; ev: () => LinkEvents; subs: Map<string, { want: Record<string, Rng[]>; last: string; n: number }> }>();
let pointing: Point | null = null;
const give = (id: string, force = false) => {
  const b = books.get(id); if (!b?.subs.size) return; const s = b.src();
  b.subs.forEach((q, to) => {
    const vals = s.read(q.want), sig = JSON.stringify([s.name, s.path, s.sheets, vals]); if (!force && sig === q.last) return;
    // hai sổ trỏ vòng vào nhau: thôi gửi sau 60 lượt liền, tới khi người dùng sửa ô
    if (++q.n > 60) return; q.last = sig; send({ t: 'vals', to, id, name: s.name, path: s.path, sheets: s.sheets, vals });
  });
};
const hello = (id: string) => { const s = books.get(id)!.src(); send({ t: 'open', id, name: s.name, path: s.path, sheets: s.sheets }); };
rx?.addEventListener('message', (e: MessageEvent<Msg>) => {
  const m = e.data;
  if (m.t === 'who') books.forEach((_, id) => hello(id));
  else if (m.t === 'open') books.forEach((b, id) => id !== m.id && b.ev().open(m.id, m.name, m.path, m.sheets));
  else if (m.t === 'gone') books.forEach((b, id) => { b.subs.delete(m.id); if (id !== m.id) b.ev().gone(m.id); });
  else if (m.t === 'want') { const b = books.get(m.to); if (!b) return; if (m.want) { b.subs.set(m.from, { want: m.want, last: '', n: 0 }); give(m.to); } else b.subs.delete(m.from); }
  else if (m.t === 'vals') books.get(m.to)?.ev().vals(m.id, m.name, m.path, m.sheets, m.vals);
  else if (m.t === 'pt') { if (!m.p && pointing && pointing.id !== m.id) return; pointing = m.p; books.forEach((b, id) => b.ev().point(m.p && m.p.id !== id ? m.p : null)); }
  else if (m.t === 'pick') books.get(m.to)?.ev().pick(m.book, m.sheet, m.a, m.b);
  else if (m.t === 'edit') books.get(m.to)?.ev().edit(m.id, m.e);
  else books.get(m.to)?.ev().key(m.key);
});
if (typeof window !== 'undefined') window.addEventListener('pagehide', () => { books.forEach((_, id) => { send({ t: 'pt', p: null, id }); send({ t: 'gone', id }); }); });

/** đưa sổ vào danh sách sổ đang mở; trả về hàm rút ra */
export function joinLinks(id: string, src: () => Src, ev: () => LinkEvents): () => void {
  books.set(id, { src, ev, subs: new Map() }); hello(id); if (pointing && pointing.id !== id) ev().point(pointing);
  return () => { books.delete(id); send({ t: 'pt', p: null, id }); send({ t: 'gone', id }); };
}
/** tên tệp, tên trang đổi */
export const tellName = (id: string) => { if (books.has(id)) hello(id); };
/** ô trong sổ đổi: gửi giá trị mới cho các sổ đang lấy; user: do người dùng sửa */
export const tellVals = (id: string, user: boolean) => { if (user) books.get(id)?.subs.forEach((q) => { q.n = 0; }); give(id); };
export const tellEdit = (id: string, e: SrcEdit) => books.get(id)?.subs.forEach((_, to) => send({ t: 'edit', to, id, e }));
export const askWho = () => send({ t: 'who' });
export const askVals = (from: string, to: string, want: Record<string, Rng[]> | null) => send({ t: 'want', to, from, want });
export const tellPoint = (id: string, p: Point | null) => { if (!p && pointing?.id !== id) return; send({ t: 'pt', p, id }); };
export const tellPick = (to: string, book: string, sheet: string, a: string, b: string) => send({ t: 'pick', to, book, sheet, a, b });
export const tellKey = (to: string, key: Key) => send({ t: 'key', to, key });

/** đường dẫn trên máy ↔ địa chỉ ghi trong tệp XLSX như Excel */
export const fileUrl = (p: string) => (/^[a-z][\w+.-]+:\/\//i.test(p) ? p : (/^([A-Za-z]:|\\\\)/.test(p) ? 'file:///' : '') + p.replace(/%/g, '%25').replace(/ /g, '%20').replace(/#/g, '%23'));
export const urlPath = (t: string, own?: string) => { let s = t.replace(/^file:\/\/\//i, (/^file:\/\/\/[A-Za-z]:/i.test(t) ? '' : '/')); try { s = decodeURIComponent(s); } catch { /* giữ nguyên */ } return /^([A-Za-z]:|[\\/])/.test(s) || /^[a-z]+:\/\//i.test(s) ? s : own ? own.replace(/[^\\/]*$/, '') + s : ''; };
