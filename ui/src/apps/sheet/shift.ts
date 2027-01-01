/* Chèn / xóa hàng, cột, ô như Excel (S18, S19 góp ý sau 1.0.2).
   - shiftBookRefs: điều chỉnh MỌI tham chiếu của sổ (công thức ở mọi trang, tên vùng, quy tắc định dạng có điều kiện,
     xác thực dữ liệu, vùng nguồn biểu đồ, vùng in) theo thao tác chèn/xóa trên một trang.
   - shiftSheet: dời ô và các vùng gắn với ô (gộp ô, định dạng có điều kiện, xác thực, bảng, lọc, ngắt trang, nhóm hàng/cột,
     độ rộng/chiều cao) khi chèn/xóa cả hàng hoặc cả cột.
   - shiftBand: dịch một phần (Chèn ô… dịch xuống/sang phải, Xóa ô… dịch lên/sang trái, hàng/cột của bảng).
   Hàm chỉ đọc sổ gốc `src` để dò, chỉ ghi vào sổ `b` (bản sao khi ghi) những ô thật sự đổi. */
import { geoOf, moveObjs } from './objs';
import { addr, colName, delBefore, insMap, parseAddr, shiftRefs, shiftRefText, shiftSpan, mapSheetRefs, XL_COLS, XL_ROWS, moveRefs, type MoveOp, type RefShift } from '../formula';
import type { Cell, Rect, SheetData } from './model';
import { tablesOf } from './table-style';

export type BandMode = 'down' | 'right' | 'up' | 'left';
const keep = <T,>(x: T | null): x is T => x !== null;

/** Điều chỉnh mọi tham chiếu trong các trang của sổ (đọc `src`, ghi `b`). memo: giá trị đã ghi ở các thao tác trước trong cùng lần sửa
 *  (nhóm nhiều trang tính) – khóa "trang!A1" */
export function shiftBookRefs(src: SheetData[], b: SheetData[], si: number, op: Omit<RefShift, 'sheet'>, memo?: Map<string, string>) {
  const tgt = src[si]?.name; if (tgt === undefined) return;
  const o: RefShift = { ...op, sheet: tgt };
  mapBookRefs(src, b, si, (v, home) => shiftRefs(v, home, o), op.axis, memo);
}
/** Cắt – dán: mọi tham chiếu của sổ tới vùng chuyển đi được đổi theo (đọc `src`, ghi `b`) */
export const moveBookRefs = (src: SheetData[], b: SheetData[], si: number, mv: MoveOp) => mapBookRefs(src, b, si, (v, home) => moveRefs(v, home, mv));
export function moveDefs(defs: Record<string, string>, mv: MoveOp): Record<string, string> {
  let out: Record<string, string> | undefined;
  for (const [k, d] of Object.entries(defs)) { const nd = moveRefs('=' + d.replace(/^=/, ''), '', mv).slice(1); if (nd !== d.replace(/^=/, '')) (out ??= { ...defs })[k] = nd; }
  return out ?? defs;
}
/** Đổi tên trang tính `old` → `name`: mọi công thức, quy tắc, vùng nguồn biểu đồ… trỏ tới trang đó đổi theo */
export function renameSheetRefs(src: SheetData[], b: SheetData[], old: string, name: string) {
  mapBookRefs(src, b, -1, (v) => mapSheetRefs(v, (n) => n.map((x) => (x.toLowerCase() === old.toLowerCase() ? name : x))));
  src.forEach((S, k) => { for (const a in S.cells) { const l = S.cells[a].link; if (l && !/^[a-z]+:/i.test(l) && l.includes('!')) { const h = l.startsWith('#'), n = mapSheetRefs('=' + l.replace(/^#/, ''), (x) => x.map((y) => (y.toLowerCase() === old.toLowerCase() ? name : y))).slice(1); if ((h ? '#' : '') + n !== l) b[k].cells[a] = { ...b[k].cells[a], link: (h ? '#' : '') + n }; } } });
}
/** Xóa các trang tính `gone`: tham chiếu tới trang bị xóa thành #REF!; đầu mút của dãy trang (Quý1:Quý4!A1) lùi vào trang còn lại kế bên */
export function deleteSheetRefs(src: SheetData[], b: SheetData[], gone: Set<number>) {
  const fix = delSheetMap(src, gone); mapBookRefs(src, b, -1, (v) => mapSheetRefs(v, fix));
}
function delSheetMap(src: SheetData[], gone: Set<number>) {
  const at = (n: string) => src.findIndex((s) => s.name.toLowerCase() === n.toLowerCase());
  return (n: string[]): string[] | null => {
    const i = at(n[0]), j = n[1] === undefined ? i : at(n[1]); if (i < 0 || j < 0 || (!gone.has(i) && !gone.has(j))) return n;
    let lo = Math.min(i, j), hi = Math.max(i, j); while (lo <= hi && gone.has(lo)) lo++; while (hi >= lo && gone.has(hi)) hi--;
    return lo > hi ? null : n[1] === undefined ? n : lo === hi ? [src[lo].name] : [src[i <= j ? lo : hi].name, src[i <= j ? hi : lo].name];
  };
}
/** bảng tên (Định nghĩa tên) sau khi đổi tên hoặc xóa trang tính */
export function mapDefs(defs: Record<string, string>, src: SheetData[], op: { old: string; name: string } | { gone: Set<number> }): Record<string, string> {
  const fn = 'gone' in op ? delSheetMap(src, op.gone) : (n: string[]) => n.map((x) => (x.toLowerCase() === op.old.toLowerCase() ? op.name : x));
  let out: Record<string, string> | undefined;
  for (const [k, d] of Object.entries(defs)) { const nd = mapSheetRefs('=' + d.replace(/^=/, ''), fn).slice(1); if (nd !== d.replace(/^=/, '')) (out ??= { ...defs })[k] = nd; }
  // tên riêng của trang tính đi theo tên trang; trang bị xóa thì bỏ tên
  for (const k of Object.keys(out ?? defs)) {
    const i = k.lastIndexOf('!'); if (i < 0) continue; const h = k.slice(0, i).toLowerCase();
    if ('gone' in op) { if ([...op.gone].some((g) => src[g]?.name.toLowerCase() === h)) delete (out ??= { ...defs })[k]; }
    else if (h === op.old.toLowerCase()) { out ??= { ...defs }; out[op.name + k.slice(i)] = out[k]; delete out[k]; }
  }
  return out ?? defs;
}
export function mapBookRefs(src: SheetData[], b: SheetData[], si: number, map: (f: string, home: string) => string, axis?: 'row' | 'col', memo?: Map<string, string>) {
  src.forEach((S0, k) => {
    const home = S0.name, local = k === si;
    let S: SheetData | null = null;
    const sheetOf = () => (S ??= b[k]);
    for (const a in S0.cells) {
      const v = memo?.get(k + '!' + a) ?? S0.cells[a].v;
      if (!v || v.charCodeAt(0) !== 61 /* = */ || (!local && !v.includes('!'))) continue;
      const nv = map(v, home);
      if (nv !== v) { sheetOf().cells[a] = { ...S0.cells[a], v: nv }; memo?.set(k + '!' + a, nv); }
    }
    const fx = (f?: string) => (f && f.startsWith('=') ? map(f, home) : f);
    if (S0.cf?.some((x) => [x.formula, x.a, x.b].some((f) => f && f.startsWith('=') && fx(f) !== f))) {
      sheetOf().cf = sheetOf().cf!.map((x) => ({ ...x, ...(x.formula ? { formula: fx(x.formula) } : {}), ...(x.a ? { a: fx(x.a) } : {}), ...(x.b ? { b: fx(x.b) } : {}) }));
    }
    const tx = (t?: string) => (t ? map('=' + t.replace(/^=/, ''), home).slice(1) : t);
    if (S0.valid?.some((x) => tx(x.f1) !== x.f1 || tx(x.f2) !== x.f2)) sheetOf().valid = sheetOf().valid!.map((x) => ({ ...x, ...(x.f1 ? { f1: tx(x.f1) } : {}), ...(x.f2 ? { f2: tx(x.f2) } : {}) }));
    if (S0.pivots?.some((p) => tx(p.src) !== p.src)) sheetOf().pivots = sheetOf().pivots!.map((p) => ({ ...p, src: tx(p.src) ?? p.src }));
    if (S0.sparks?.some((g) => g.items.some((x) => tx(x.src) !== x.src))) sheetOf().sparks = sheetOf().sparks!.map((g) => ({ ...g, items: g.items.map((x) => ({ ...x, src: tx(x.src) ?? x.src })) }));
    if (S0.charts?.some((c) => c.refs && JSON.stringify(c.refs) !== JSON.stringify(chartRefs(c.refs, tx)))) sheetOf().charts = sheetOf().charts!.map((c) => (c.refs ? { ...c, refs: chartRefs(c.refs, tx) } : c));
    if (local) {
      const st = S0.setup, pa = tx(st.printArea), tr = axis === 'row' ? tx(st.titleRows) : st.titleRows, tc = axis === 'col' ? tx(st.titleCols) : st.titleCols;
      if (pa !== st.printArea || tr !== st.titleRows || tc !== st.titleCols) sheetOf().setup = { ...st, printArea: pa ?? '', titleRows: tr ?? '', ...(tc !== undefined ? { titleCols: tc } : {}) };
    }
  });
}
/** Tên vùng (Định nghĩa tên) theo thao tác chèn/xóa trên trang `sheet`; trả về bảng tên mới, hoặc chính `defs` nếu không đổi */
export function shiftDefs(defs: Record<string, string>, sheet: string, op: Omit<RefShift, 'sheet'>): Record<string, string> {
  let out: Record<string, string> | undefined;
  for (const [k, d] of Object.entries(defs)) { const nd = shiftRefText(d, '', { ...op, sheet }); if (nd !== d) (out ??= { ...defs })[k] = nd; }
  return out ?? defs;
}
const chartRefs = <T extends { cat?: string; ser: { name?: string; vals: string }[] }>(r: T, tx: (t?: string) => string | undefined): T =>
  ({ ...r, ...(r.cat ? { cat: tx(r.cat) } : {}), ser: r.ser.map((x) => ({ ...x, ...(x.name ? { name: tx(x.name) } : {}), vals: tx(x.vals) ?? x.vals })) });

/** Ô có dữ liệu sẽ bị đẩy ra ngoài trang tính (Excel từ chối để tránh mất dữ liệu) */
export function pushesOff(s: SheetData, axis: 'row' | 'col', n: number, band?: [number, number]): boolean {
  const max = axis === 'row' ? XL_ROWS : XL_COLS;
  for (const a in s.cells) {
    const p = parseAddr(a); if (!p || !s.cells[a].v) continue;
    const k = axis === 'row' ? p[0] : p[1], x = axis === 'row' ? p[1] : p[0];
    if (k + n >= max && (!band || (x >= band[0] && x <= band[1]))) return true;
  }
  return false;
}

/** Dời ô và mọi vùng gắn với ô khi chèn (delta > 0) / xóa (delta < 0) cả hàng hoặc cả cột của trang `s` (công thức đã điều chỉnh trước bằng shiftBookRefs) */
/** chèn hàng ngay trên hàng tổng của bảng: hàm ở hàng tổng tính luôn các hàng mới như Excel (vùng của nó vốn dừng ở hàng cuối cũ) */
export function growTotals(s: SheetData, at: number, delta: number) {
  for (const t of tablesOf(s)) {
    if (!t.total || t.r1 !== at + delta) continue;
    for (let c = t.c0; c <= t.c1; c++) {
      const a = addr(t.r1, c), x = s.cells[a], col = colName(c); if (!x?.v.startsWith('=SUBTOTAL(')) continue;
      const v = x.v.replace(new RegExp(`(${col}\\d+:${col})${at}(?=\\))`), `$1${at + delta}`); if (v !== x.v) s.cells[a] = { ...x, v };
    }
  }
}
export function shiftSheet(s: SheetData, axis: 'row' | 'col', at: number, delta: number, del?: number[], ins?: number[]) {
  // vị trí mới của hàng/cột k, -1 = bị xóa
  const gone = del && new Set(del);
  const to = (k: number) => (ins ? insMap(ins, k) : gone ? (gone.has(k) ? -1 : k - delBefore(del!, k)) : k < at ? k : delta < 0 && k < at - delta ? -1 : k + delta);
  const geo0 = geoOf(s);
  const out: Record<string, Cell> = {};
  const max = axis === 'row' ? XL_ROWS : XL_COLS;
  for (const [a, cell] of Object.entries(s.cells)) {
    const p = parseAddr(a)!;
    const k = axis === 'row' ? p[0] : p[1];
    const nk = to(k);
    if (nk < 0 || nk >= max) continue;
    out[axis === 'row' ? addr(nk, p[1]) : addr(p[0], nk)] = cell;
  }
  s.cells = out;
  const shiftMap = (m?: Record<number, number>) => {
    if (!m) return m;
    const w: Record<number, number> = {};
    Object.entries(m).forEach(([c, v]) => { const n = to(+c); if (n >= 0) w[n] = v; });
    return w;
  };
  if (axis === 'col') { s.colW = shiftMap(s.colW); if (s.hidW) s.hidW = shiftMap(s.hidW); }
  if (axis === 'col' && s.lockC) s.lockC = shiftMap(s.lockC); else if (axis === 'row' && s.lockR) s.lockR = shiftMap(s.lockR);
  // định dạng mặc định của cột: đoạn cột dời/giãn/co theo; cột chèn mới nằm trong đoạn thì cùng định dạng
  if (axis === 'col' && s.colFmt) { const l = s.colFmt.map((f) => { const sp = shiftSpan(f.c0, f.c1, at, delta, max, del, ins); return sp ? { ...f, c0: sp[0], c1: sp[1] } : null; }).filter((f): f is NonNullable<typeof f> => !!f); if (l.length) s.colFmt = l; else delete s.colFmt; }
  if (axis === 'row') { s.rowH = shiftMap(s.rowH); if (s.hidH) s.hidH = shiftMap(s.hidH); }
  /* Vùng gắn với ô (gộp ô, định dạng có điều kiện, xác thực, bảng, lọc) giãn/co/dời theo như Excel:
     chèn ở giữa vùng → vùng dài thêm; xóa → vùng ngắn lại, xóa hết thì bỏ vùng */
  const [k0, k1] = axis === 'row' ? (['r0', 'r1'] as const) : (['c0', 'c1'] as const);
  const shiftRect = <T extends Rect>(x: T): T | null => {
    const sp = shiftSpan(x[k0], x[k1], at, delta, max, del, ins); if (!sp) return null;
    return { ...x, [k0]: sp[0], [k1]: sp[1] };
  };
  shiftRects(s, shiftRect, axis === 'col' ? { at, delta } : undefined);
  if (s.breaks) {
    const key = axis === 'row' ? 'rows' : 'cols';
    s.breaks = { ...s.breaks, [key]: s.breaks[key].map(to).filter((x) => x > 0) };
  }
  const og = axis === 'row' ? 'groups' : 'colGroups';
  if (s[og]) s[og] = s[og]!.map((g) => { const sp = shiftSpan(g.r0, g.r1, at, delta, max, del, ins); return sp ? { ...g, r0: sp[0], r1: sp[1] } : null; }).filter(keep);
  /* Hàng/cột chèn mới lấy định dạng của hàng trên/cột trái (Excel: "Định dạng giống phía trên/bên trái") – viền, màu, kiểu số, cỡ; không chép nội dung.
     Chèn ngay dưới hàng tiêu đề bảng thì lấy định dạng hàng dữ liệu bên dưới; dải màu của bảng là lớp kiểu bảng tự tính lại. */
  if (ins) inheritMany(s, ins);
  else if (delta > 0) {
    const t = axis === 'row' ? tablesOf(s).find((x) => at - 1 >= x.r0 && at - 1 <= x.r1 && at + delta <= x.r1) : undefined;
    let from = at > 0 ? at - 1 : at + delta;
    if (axis === 'row' && t && at - 1 === t.r0 && at + delta <= t.r1) from = at + delta;
    inheritFormat(s, axis, from, at, delta);
    if (axis === 'col' && s.colW?.[from] !== undefined) for (let j = at; j < at + delta; j++) s.colW[j] = s.colW[from];
    if (axis === 'row' && s.rowH?.[from] !== undefined && s.rowH[from] > 0) for (let j = at; j < at + delta; j++) s.rowH[j] = s.rowH[from];
  }
  if (axis === 'row' && delta > 0 && !ins) growTotals(s, at, delta);
  moveObjs(s, geo0, axis, to);
}

/** chép định dạng (không chép nội dung) của hàng/cột `from` sang các hàng/cột mới [at, at+n), giới hạn trong dải `band` nếu có */
function inheritFormat(s: SheetData, axis: 'row' | 'col', from: number, at: number, n: number, band?: [number, number]) {
  const add: Record<string, Cell> = {};
  for (const [a, cell] of Object.entries(s.cells)) {
    const q = parseAddr(a); if (!q || !cell.s) continue;
    if ((axis === 'row' ? q[0] : q[1]) !== from) continue;
    const x = axis === 'row' ? q[1] : q[0];
    if (band && (x < band[0] || x > band[1])) continue;
    const st = { ...cell.s }; if (st.fmt === 'checkbox') delete st.fmt;
    for (let j = at; j < at + n; j++) add[axis === 'row' ? addr(j, q[1]) : addr(q[0], j)] = { v: '', s: st };
  }
  Object.assign(s.cells, add);
}

/** các hàng chèn mới `ins` (vị trí cuối, tăng dần) lấy định dạng và chiều cao của hàng ngay trên; đọc trang tính một lượt */
function inheritMany(s: SheetData, ins: number[]) {
  const set = new Set(ins), from = new Map<number, number[]>(); // hàng nguồn → các hàng mới lấy theo
  let src = -1;
  for (const r of ins) { if (!set.has(r - 1)) src = r - 1; if (src < 0) continue; const l = from.get(src); if (l) l.push(r); else from.set(src, [r]); }
  const add: Record<string, Cell> = {};
  for (const [a, cell] of Object.entries(s.cells)) {
    if (!cell.s) continue;
    const q = parseAddr(a), rows = q && from.get(q[0]); if (!rows) continue;
    const st = { ...cell.s }; if (st.fmt === 'checkbox') delete st.fmt;
    for (const r of rows) add[addr(r, q[1])] = { v: '', s: st };
  }
  Object.assign(s.cells, add);
  const h = s.rowH; if (h) for (const [r, rows] of from) if (h[r] > 0) for (const n of rows) h[n] = h[r];
}
/** Xóa các hàng `del` rồi chèn các hàng trống ở vị trí cuối `ins` (đều tăng dần) trong một lượt đọc sổ – kết quả như làm từng hàng một */
export function rowSteps(sheet: SheetData, del: number[], ins: number[]): Omit<RefShift, 'sheet'>[] {
  const out: Omit<RefShift, 'sheet'>[] = [];
  if (del.length) out.push({ axis: 'row', at: del[0], delta: -del.length, del });
  // có Bảng, hoặc chèn ngay hàng đầu trang tính: luật lấy định dạng khác, chèn từng hàng
  if (ins.length && (ins[0] === 0 || tablesOf(sheet).length)) ins.forEach((at) => out.push({ axis: 'row', at, delta: 1 }));
  else if (ins.length) out.push({ axis: 'row', at: ins[0], delta: ins.length, ins });
  return out;
}

/** áp dời vùng cho mọi vùng gắn với ô của trang; colHdr: chèn/xóa cột trong bảng không có hàng tiêu đề thì chèn/bỏ tên cột nhớ (hdr) */
function shiftRects(s: SheetData, fn: <T extends Rect>(x: T) => T | null, colHdr?: { at: number; delta: number }) {
  if (s.merges) s.merges = s.merges.map(fn).filter(keep).filter((m) => m.r1 > m.r0 || m.c1 > m.c0);
  if (s.cf) s.cf = s.cf.map((x) => {
    const areas = [x, ...(x.more ?? [])].map((a) => fn({ r0: a.r0, c0: a.c0, r1: a.r1, c1: a.c1 })).filter(keep);
    if (!areas.length) return null;
    const y = { ...x, ...areas[0] };
    if (areas.length > 1) y.more = areas.slice(1); else delete y.more;
    return y;
  }).filter(keep);
  if (s.valid) s.valid = s.valid.map(fn).filter(keep);
  // PivotTable: ô neo và vùng báo cáo dời theo (thao tác cắt qua báo cáo đã bị chặn trước đó)
  if (s.pivots) s.pivots = s.pivots.map((p) => { const a = fn({ r0: p.r, c0: p.c, r1: p.r, c1: p.c }); if (!a) return null; const o = p.out ? fn(p.out) : null; return { ...p, r: a.r0, c: a.c0, ...(o ? { out: o } : {}) }; }).filter(keep);
  // Sparkline: ô vị trí dời theo; ô bị xóa thì bỏ sparkline, nhóm rỗng thì bỏ nhóm
  if (s.sparks) s.sparks = s.sparks.map((g) => { const items = g.items.map((x) => { const a = fn({ r0: x.r, c0: x.c, r1: x.r, c1: x.c }); return a ? { ...x, r: a.r0, c: a.c0 } : null; }).filter(keep); return items.length ? { ...g, items } : null; }).filter(keep);
  if (s.sparks && !s.sparks.length) delete s.sparks;
  // Cho phép sửa vùng: các vùng dời/giãn/co theo như Excel, vùng bị xóa hết thì bỏ
  if (s.editRanges) {
    s.editRanges = s.editRanges.map((er) => { const refs = er.refs.map((x) => fn(x)).filter(keep); return refs.length ? { ...er, refs } : null; }).filter(keep);
    if (!s.editRanges.length) delete s.editRanges;
  }
  const tbls0 = tablesOf(s);
  if (tbls0.length) {
    s.tables = tbls0.map((t) => {
      const y = fn(t); if (!y) return null;
      if (y.hdr && colHdr) {
        const h = [...y.hdr], i = colHdr.at - t.c0, d = colHdr.delta;
        if (d > 0 && i > 0 && i <= h.length) h.splice(i, 0, ...Array.from({ length: d }, () => ''));
        else if (d < 0) h.splice(Math.max(0, i), Math.max(0, Math.min(h.length, i - d) - Math.max(0, i)));
        y.hdr = h;
      }
      return y;
    }).filter(keep);
    delete s.tableStyle;
    if (!s.tables.length) delete s.tables;
  }
  if (s.filter) { const f = fn(s.filter); if (f) s.filter = f; else delete s.filter; }
}

/** thông tin dịch một phần: trục, vị trí, số ô dịch (âm = xóa), dải trên trục kia */
export function bandOp(mode: BandMode, x: Rect): { axis: 'row' | 'col'; at: number; delta: number; band: [number, number] } {
  const v = mode === 'down' || mode === 'up';
  const n = v ? x.r1 - x.r0 + 1 : x.c1 - x.c0 + 1;
  return { axis: v ? 'row' : 'col', at: v ? x.r0 : x.c0, delta: mode === 'down' || mode === 'right' ? n : -n, band: v ? [x.c0, x.c1] : [x.r0, x.r1] };
}

/** Vùng bị dịch một phần cắt ngang ô gộp / bảng / vùng lọc → Excel không cho dịch; trả về lời báo, hoặc null nếu được */
export function bandProblem(s: SheetData, mode: BandMode, x: Rect): string | null {
  const { axis, at, band } = bandOp(mode, x);
  const row = axis === 'row';
  // vùng chịu ảnh hưởng: từ `at` trở đi trên trục dịch, trong dải `band` trên trục kia
  const hits = (q: Rect) => (row ? q.r1 >= at : q.c1 >= at) && (row ? q.c1 >= band[0] && q.c0 <= band[1] : q.r1 >= band[0] && q.r0 <= band[1]);
  const inside = (q: Rect) => (row ? q.c0 >= band[0] && q.c1 <= band[1] : q.r0 >= band[0] && q.r1 <= band[1]);
  if (s.merges?.some((m) => hits(m) && !inside(m))) return 'Không thể dịch ô: thao tác sẽ cắt ngang ô đã gộp. Hãy bỏ gộp ô hoặc chọn vùng chứa trọn ô gộp.';
  if (tablesOf(s).some((t) => hits(t) && !inside(t))) return 'Thao tác này không được phép: thao tác đang cố dịch một phần ô của bảng trên trang tính. Hãy chọn cả hàng/cột hoặc dùng Chèn/Xóa hàng, cột của bảng.';
  if (s.filter && hits(s.filter) && !inside(s.filter)) return 'Không thể dịch một phần vùng đang lọc. Hãy tắt Lọc hoặc chọn cả hàng/cột.';
  return null;
}

/** Dịch một phần: chỉ các ô trong dải band (công thức đã điều chỉnh trước bằng shiftBookRefs) */
export function shiftBand(s: SheetData, mode: BandMode, x: Rect, del?: number[]) {
  const { axis, at, delta, band } = bandOp(mode, x);
  const row = axis === 'row', max = row ? XL_ROWS : XL_COLS;
  const out: Record<string, Cell> = {};
  for (const [a, cell] of Object.entries(s.cells)) {
    const p = parseAddr(a); if (!p) continue;
    const k = row ? p[0] : p[1], o = row ? p[1] : p[0];
    if (o < band[0] || o > band[1] || k < at) { out[a] = cell; continue; }
    const sp = shiftSpan(k, k, at, delta, max, del); if (!sp) continue;
    const nk = sp[0];
    out[row ? addr(nk, o) : addr(o, nk)] = cell;
  }
  s.cells = out;
  const [k0, k1] = row ? (['r0', 'r1'] as const) : (['c0', 'c1'] as const);
  const [x0, x1] = row ? (['c0', 'c1'] as const) : (['r0', 'r1'] as const);
  const fn = <T extends Rect>(q: T): T | null => {
    if (q[x0] < band[0] || q[x1] > band[1]) return q; // nằm ngoài (hoặc vắt qua – đã chặn ở bandProblem với gộp ô/bảng/lọc)
    const sp = shiftSpan(q[k0], q[k1], at, delta, max, del); if (!sp) return null;
    return { ...q, [k0]: sp[0], [k1]: sp[1] };
  };
  shiftRects(s, fn, !row ? { at, delta } : undefined);
  if (delta > 0 && at > 0) inheritFormat(s, axis, at - 1, at, delta, band);
}
