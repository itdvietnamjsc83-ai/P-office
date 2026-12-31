/* Bảng trên trang chiếu: chọn vùng ô và định dạng đúng các ô đang chọn (31/12/2026, P18). Mọi hàm nhận Shape, trả phần cần đổi; ô ngoài vùng giữ nguyên.
   sh.over: bảng dùng kiểu bảng, cellFmt chỉ ghi phần ô nào khác kiểu (ô null hoặc không có màu tô → theo kiểu bảng). */
import type { CellFmt, Para, Rich, Run, Shape } from './model';
import { plainOf, richFromPlain } from './rich';
import { blankFmt, cellSource, mapSplice, respan, spanOf, tableOrig } from './table-xml';
import { paraLen, richOfPlain, type PlainBase } from './textfmt';

export type CellRng = { id: string; r0: number; c0: number; r1: number; c1: number };
export const covered = (sh: Shape, r: number, c: number) => !!sh.cellFmt?.[r]?.[c]?.merged || sh.span?.[r]?.[c] === 0;
/** nới vùng cho đủ ô gộp */
export function growRng(sh: Shape, g: CellRng): CellRng {
  let { r0, c0, r1, c1 } = { r0: Math.min(g.r0, g.r1), c0: Math.min(g.c0, g.c1), r1: Math.max(g.r0, g.r1), c1: Math.max(g.c0, g.c1) };
  for (let more = true; more;) {
    more = false;
    sh.rows!.forEach((x, r) => x.forEach((_, c) => { const s = spanOf(sh, r, c); if (!s || r > r1 || c > c1 || r + s[1] - 1 < r0 || c + s[0] - 1 < c0) return;
      if (r < r0) { r0 = r; more = true; } if (c < c0) { c0 = c; more = true; } if (r + s[1] - 1 > r1) { r1 = r + s[1] - 1; more = true; } if (c + s[0] - 1 > c1) { c1 = c + s[0] - 1; more = true; } }));
  }
  return { id: g.id, r0, c0, r1, c1 };
}
/** các ô thật (không kể ô bị gộp) trong vùng; không có vùng = cả bảng */
export function cellsOf(sh: Shape, g?: CellRng | null): [number, number][] {
  const l: [number, number][] = [];
  sh.rows!.forEach((x, r) => x.forEach((_, c) => { if ((!g || (r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1)) && !covered(sh, r, c)) l.push([r, c]); }));
  return l;
}
/** chữ của ô có định dạng riêng, khớp với nội dung đang hiện; undefined = ô theo kiểu bảng */
export function ownRich(sh: Shape, r: number, c: number): Rich | undefined {
  const f = sh.cellFmt?.[r]?.[c]?.rich, t = sh.rows![r][c]; if (!f) return undefined;
  if (plainOf(f) === t) return f;
  const [a, b, fresh] = cellSource(sh, r, c); if (!fresh && f === sh.cellFmt0?.[a]?.[b]?.rich && tableOrig(sh)?.rows?.[a]?.[b] === t) return f;
  return richFromPlain(f, t);
}
export function cellRich(sh: Shape, r: number, c: number, base: PlainBase): Rich {
  const own = ownRich(sh, r, c); if (own) return own;
  const hd = r === 0 && !!sh.hdr;
  const x = richOfPlain(sh.rows![r][c], { ...base, bullets: false, ...(hd ? { b: true, color: '#FFFFFF' } : {}), algn: 'l', ins: [0, 0, 0, 0], anchor: 't', bRaw: undefined, fit: undefined }).rich;
  return { ...x, paras: x.paras.map((p) => ({ ...p, own: true })) }; // lưu ra tệp ghi đủ cỡ, phông, màu, đậm của chữ: ô không có chỗ nào khác để kế thừa
}
/** đổi định dạng các ô; ô khác giữ nguyên */
export function putCells(sh: Shape, cells: [number, number][], fn: (f: CellFmt, r: number, c: number) => CellFmt): Partial<Shape> {
  const m = sh.cellFmt ? sh.cellFmt.map((x) => [...x]) : sh.rows!.map((x) => x.map(() => null as CellFmt | null));
  for (const [r, c] of cells) (m[r] ??= [])[c] = fn(m[r][c] ?? {}, r, c);
  return { cellFmt: m, ...(sh.cellFmt ? {} : { over: true }) };
}
/** áp fn cho đoạn chữ; đoạn trống thì đổi định dạng chờ của đoạn (gõ vào ra đúng kiểu) */
export const emptyToo = (fn: (x: Run, p: Para) => Run) => (r: Rich): Rich => ({ ...r, paras: r.paras.map((p) => {
  if (paraLen(p)) return p;
  const x = fn({ t: '', sz: p.sz, color: p.color, font: p.font, ...(p.b ? { b: true } : {}), ...(p.i ? { i: true } : {}), ...(p.u ? { u: true } : {}) }, p);
  return { ...p, runs: p.runs.filter((k) => k.br), sz: x.sz, color: x.color, font: x.font, b: x.b, i: x.i, u: x.u };
}) });
/** xóa nội dung, giữ định dạng ô và kiểu chữ */
export function clearCells(sh: Shape, cells: [number, number][]): Partial<Shape> {
  const rows = sh.rows!.map((x) => [...x]); cells.forEach(([r, c]) => { rows[r][c] = ''; });
  if (!sh.cellFmt) return { rows };
  return { rows, ...putCells(sh, cells, (f) => {
    if (!f.rich) return f; const p = f.rich.paras[0], x = p?.runs.find((k) => !k.br);
    return { ...f, rich: { ...f.rich, paras: p ? [{ ...p, lvl: 0, runs: [], ...(x ? { sz: x.sz, color: x.color, font: x.font, b: x.b, i: x.i, u: x.u } : {}) }] : [] } };
  }) };
}
/** màu viền của các ô; cạnh chung với ô bên cạnh đổi theo để không bị đè */
export function lineCells(sh: Shape, cells: [number, number][], color: string): Partial<Shape> {
  const v = color === 'transparent' ? 'none' : `1px solid ${color}`, on = new Set<string>();
  for (const [r, c] of cells) { const s = spanOf(sh, r, c) ?? [1, 1]; for (let a = 0; a < s[1]; a++) for (let b = 0; b < s[0]; b++) on.add(`${r + a},${c + b}`); }
  const side: [number, number][] = [[-1, 0], [0, 1], [1, 0], [0, -1]], touch = new Map<string, number[]>();
  const all = cellsOf(sh); for (const [r, c] of all) {
    const s = spanOf(sh, r, c) ?? [1, 1]; if (on.has(`${r},${c}`)) { touch.set(`${r},${c}`, [0, 1, 2, 3]); continue; }
    const l = side.flatMap(([dr, dc], i) => { const n = dr ? s[0] : s[1]; for (let k = 0; k < n; k++) if (on.has(dr ? `${dr < 0 ? r - 1 : r + s[1]},${c + k}` : `${r + k},${dc < 0 ? c - 1 : c + s[0]}`)) return [i]; return []; });
    if (l.length) touch.set(`${r},${c}`, l);
  }
  return putCells(sh, all.filter(([r, c]) => touch.has(`${r},${c}`)), (f, r, c) => { const bd = [...(f.bd ?? [undefined, undefined, undefined, undefined])] as NonNullable<CellFmt['bd']>; touch.get(`${r},${c}`)!.forEach((i) => { bd[i] = v; }); return { ...f, bd }; });
}
/** phần bảng đang chọn thành một bảng riêng (Sao chép vùng ô) */
export function subTable(sh: Shape, g: CellRng): Shape {
  const cut = <T>(m: T[][] | undefined) => m?.slice(g.r0, g.r1 + 1).map((x) => x.slice(g.c0, g.c1 + 1)), n = sh.rows![0].length, all = sh.colW?.length === n ? sh.colW : Array<number>(n).fill(1 / n), cw = all.slice(g.c0, g.c1 + 1), tot = cw.reduce((a, b) => a + b, 0) || 1;
  const rh = sh.rowH?.length === sh.rows!.length ? sh.rowH : sh.rows!.map(() => sh.h / sh.rows!.length), hs = rh.slice(g.r0, g.r1 + 1), all0 = rh.reduce((a, b) => a + b, 0) || 1;
  return { ...sh, rows: cut(sh.rows)!, cellFmt: cut(sh.cellFmt), span: cut(sh.span), colW: cw.map((x) => x / tot), w: sh.w * tot, h: (sh.h * hs.reduce((a, b) => a + b, 0)) / all0, rowH: sh.rowH ? hs : undefined, hdr: sh.hdr && g.r0 === 0, kobj: undefined, kpart: undefined, orig: undefined, tmap: undefined, cellFmt0: undefined };
}
/** dán bảng đã chép vào các ô từ ô (r, c); ô ngoài bảng bỏ qua */
export function pasteCells(sh: Shape, src: Shape, r: number, c: number, base: PlainBase): Partial<Shape> {
  const rows = sh.rows!.map((x) => [...x]), l: [number, number][] = [];
  src.rows!.forEach((x, a) => x.forEach((t, b) => { if (rows[r + a]?.[c + b] === undefined || covered(sh, r + a, c + b) || covered(src, a, b)) return; rows[r + a][c + b] = t; l.push([r + a, c + b]); }));
  return { rows, ...putCells(sh, l, (f, y, x) => { const g = src.cellFmt?.[y - r]?.[x - c]; return { ...f, ...(g?.fill ? { fill: g.fill } : {}), ...(g?.anchor ? { anchor: g.anchor } : {}), rich: cellRich(src, y - r, x - c, base) }; }) };
}
export type TblOp = 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol';
/** chèn/xóa một hàng, cột tại ô (r, c); null = không làm được (chỉ còn một hàng/cột) */
export function tableStep(sh: Shape, op: TblOp, r: number, c: number): Partial<Shape> | null {
  let rows = sh.rows!.map((x) => [...x]); const cols = rows[0].length; let colW = sh.colW ?? rows[0].map(() => 1 / cols);
  if (op === 'rowAbove' || op === 'rowBelow') rows.splice(op === 'rowAbove' ? r : r + 1, 0, Array(cols).fill(''));
  else if (op === 'delRow') { if (rows.length <= 1) return null; rows.splice(r, 1); }
  else if (op === 'colLeft' || op === 'colRight') { const at = op === 'colLeft' ? c : c + 1; rows = rows.map((x) => { const y = [...x]; y.splice(at, 0, ''); return y; }); colW = [...colW]; colW.splice(at, 0, 1 / cols); const t = colW.reduce((a, b) => a + b, 0); colW = colW.map((v) => v / t); }
  else { if (cols <= 1) return null; rows = rows.map((x) => { const y = [...x]; y.splice(c, 1); return y; }); colW = [...colW]; colW.splice(c, 1); const t = colW.reduce((a, b) => a + b, 0); colW = colW.map((v) => v / t); }
  // bảng đọc từ tệp: định dạng từng ô, chiều cao hàng và ánh xạ về ô gốc đi theo; hàng/cột mới chép kiểu của hàng/cột cạnh
  const row = op === 'rowAbove' || op === 'rowBelow' || op === 'delRow', del = op.startsWith('del');
  const at = op === 'rowBelow' ? r + 1 : op === 'colRight' ? c + 1 : row ? r : c, src = row ? r : c;
  const cellFmt = sh.cellFmt && (row ? (del ? sh.cellFmt.filter((_, i) => i !== at) : [...sh.cellFmt.slice(0, at), sh.cellFmt[src].map(blankFmt), ...sh.cellFmt.slice(at)])
    : sh.cellFmt.map((x) => (del ? x.filter((_, i) => i !== at) : [...x.slice(0, at), blankFmt(x[src]), ...x.slice(at)])));
  const tmap = sh.kobj ? { r: row ? mapSplice(sh.tmap?.r, sh.rows!.length, at, del, src) : sh.tmap?.r ?? sh.rows!.map((_, i) => i), c: row ? sh.tmap?.c ?? sh.rows![0].map((_, i) => i) : mapSplice(sh.tmap?.c, cols, at, del, src) } : undefined;
  const rowH = row && sh.rowH?.length === sh.rows!.length ? (del ? sh.rowH.filter((_, i) => i !== at) : [...sh.rowH.slice(0, at), sh.rowH[src], ...sh.rowH.slice(at)]) : sh.rowH;
  const h = op.startsWith('row') ? sh.h + Math.round(sh.h / sh.rows!.length) : op === 'delRow' ? Math.max(30, sh.h - Math.round(sh.h / sh.rows!.length)) : sh.h;
  const n = respan(sh, rows, cellFmt, row, at, del);
  return { colW, h, rowH, rows: n.rows, span: n.span, ...(n.cellFmt ? { cellFmt: n.cellFmt } : {}), ...(tmap ? { tmap } : {}) };
}
