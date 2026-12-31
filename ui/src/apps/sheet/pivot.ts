/* PivotTable như Excel cho Windows (Microsoft 365):
   - bộ nhớ đệm (cache) chụp nguồn dữ liệu lúc tạo/Làm mới – sửa nguồn không tự cập nhật báo cáo, như Excel;
   - bốn vùng Bộ lọc / Cột / Hàng / Giá trị; hàm tóm tắt (Tổng, Đếm, Trung bình…), Hiện giá trị dưới dạng (% tổng…);
   - bố cục Thu gọn / Phác thảo / Dạng bảng, tổng phụ đầu/cuối nhóm/không hiện, tổng cuối hàng/cột, kiểu PivotTable;
   - lọc mục theo trường (Bộ lọc, nhãn hàng/cột, Slicer dùng chung `hide`), sắp xếp mục A→Z / Z→A;
   - vẽ ra ô của trang tính (báo cáo chỉ đọc) – vùng `out` là phần báo cáo chiếm. */
import type { BorderK, Cell, Rect, SheetData, Style, TsDef } from './model';
import { pivotElStyle, type PvGeo } from './ts-custom';
import { groupKind, groupLabel, groupOf, type PvGroup } from './pivot-group';

export type PvFn = 'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNums' | 'stdDev' | 'stdDevp' | 'var' | 'varp';
export const PV_FNS: [PvFn, string][] = [
  ['sum', 'Tổng'], ['count', 'Đếm'], ['average', 'Trung bình'], ['max', 'Lớn nhất'], ['min', 'Nhỏ nhất'], ['product', 'Tích'],
  ['countNums', 'Đếm số'], ['stdDev', 'Độ lệch chuẩn'], ['stdDevp', 'Độ lệch chuẩn tổng thể'], ['var', 'Phương sai'], ['varp', 'Phương sai tổng thể'],
];
export const fnLabel = (fn: PvFn) => PV_FNS.find((x) => x[0] === fn)?.[1] ?? fn;
export type PvShow = 'normal' | 'pctGrand' | 'pctCol' | 'pctRow';
export const PV_SHOWS: [PvShow, string][] = [['normal', 'Không tính toán'], ['pctGrand', '% của Tổng Cuối'], ['pctCol', '% của Tổng Cột'], ['pctRow', '% của Tổng Hàng']];

/** grp: các trường đang nhóm (sheet/pivot-group.ts); recs của trường nhóm chứa khóa mục, giá trị gốc theo từng bản ghi nằm ở raw */
export type PvCache = { fields: string[]; recs: (string | number)[][]; fmts: (string | undefined)[]; grp?: PvGroup[]; raw?: Record<string, (string | number)[]> };
export type PvField = { f: string; sort?: 'asc' | 'desc' };
export type PvVal = { f: string; fn: PvFn; name?: string; show?: PvShow; fmt?: string };
export type PvLayout = 'compact' | 'outline' | 'tabular';
export type Pivot = {
  name: string;
  /** nguồn: 'Trang'!$A$1:$E$20 hoặc tên bảng (Định dạng như bảng) */
  src: string;
  /** ô góc trên trái của báo cáo (bộ lọc nằm phía trên) */
  r: number; c: number;
  rows: PvField[]; cols: PvField[]; vals: PvVal[]; filters: PvField[];
  /** mục bị ẩn theo trường (Bộ lọc báo cáo, lọc nhãn hàng/cột, Slicer) */
  hide?: Record<string, string[]>;
  layout?: PvLayout;
  subtotals?: 'top' | 'bottom' | 'none';
  /** Tổng cuối: grandRow = hàng tổng ở cuối báo cáo; grandCol = cột tổng bên phải */
  grandRow?: boolean; grandCol?: boolean;
  style?: string; bandRows?: boolean; bandCols?: boolean;
  /** Tiêu đề trường (Nhãn Hàng/Nhãn Cột) */
  headers?: boolean;
  cache: PvCache;
  /** vùng ô báo cáo đã vẽ lần cuối (gồm vùng bộ lọc) */
  out?: Rect;
};

export const PV_STYLES: { id: string; label: string; head: string; line: string; text?: string; band: string }[] = [
  { id: 'PivotStyleLight16', label: 'Nhạt 16 (xanh dương)', head: '#DDEBF7', line: '#9BC2E6', band: '#F2F7FC' },
  { id: 'PivotStyleLight17', label: 'Nhạt 17 (cam)', head: '#FCE4D6', line: '#F4B084', band: '#FEF6F1' },
  { id: 'PivotStyleLight21', label: 'Nhạt 21 (xanh lá)', head: '#E2EFDA', line: '#A9D08E', band: '#F4F9F1' },
  { id: 'PivotStyleLight15', label: 'Nhạt 15 (xám)', head: '#EDEDED', line: '#A6A6A6', band: '#F7F7F7' },
  { id: 'PivotStyleMedium2', label: 'Trung bình 2 (xanh dương)', head: '#4472C4', line: '#4472C4', text: '#FFFFFF', band: '#D9E1F2' },
  { id: 'PivotStyleMedium3', label: 'Trung bình 3 (cam)', head: '#ED7D31', line: '#ED7D31', text: '#FFFFFF', band: '#FCE4D6' },
  { id: 'PivotStyleMedium7', label: 'Trung bình 7 (xanh lá)', head: '#70AD47', line: '#70AD47', text: '#FFFFFF', band: '#E2EFDA' },
  { id: 'PivotStyleDark1', label: 'Tối 1 (đen)', head: '#262626', line: '#262626', text: '#FFFFFF', band: '#D9D9D9' },
];
export const pvStyleOf = (p: Pivot) => PV_STYLES.find((s) => s.id === (p.style ?? 'PivotStyleLight16')) ?? PV_STYLES[0];

export const BLANK = '(trống)';
export const PV_MSG = 'Không thể thay đổi phần này của báo cáo PivotTable.';
const SEP = '\u0001';
export const itemId = (v: string | number) => (v === '' ? '' : String(v));

/** Trường số: mọi giá trị là số, không trống → mặc định Tổng; trường ngày, trường nhóm và còn lại Đếm (như Excel) */
export function defaultFn(c: PvCache, f: string): PvFn {
  if (groupOf(c, f) || groupKind(c, f) === 'date') return 'count';
  const j = c.fields.indexOf(f);
  return c.recs.length && c.recs.every((r) => typeof r[j] === 'number') ? 'sum' : 'count';
}
export const valName = (v: PvVal) => v.name || `${fnLabel(v.fn)} của ${v.f}`;

/** Các mục (giá trị khác nhau) của một trường, đã sắp xếp như Excel: số trước, chữ theo bảng chữ cái, trống cuối */
export function fieldItems(c: PvCache, f: string, sort: 'asc' | 'desc' = 'asc'): (string | number)[] {
  const j = c.fields.indexOf(f); if (j < 0) return [];
  const seen = new Map<string, string | number>();
  for (const r of c.recs) { const v = r[j] ?? ''; const k = itemId(v); if (!seen.has(k)) seen.set(k, v); }
  return [...seen.values()].sort((a, b) => cmpItem(a, b) * (sort === 'desc' ? -1 : 1));
}
function cmpItem(a: string | number, b: string | number) {
  if (a === '' || b === '') return a === b ? 0 : a === '' ? 1 : -1;
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'number') return -1;
  if (typeof b === 'number') return 1;
  return a.localeCompare(b, 'vi', { sensitivity: 'base', numeric: true });
}

class Agg {
  cnt = 0; nums = 0; sum = 0; sq = 0; prod = 1; min = Infinity; max = -Infinity;
  add(v: string | number) {
    if (v === '') return;
    this.cnt++;
    if (typeof v === 'number') { this.nums++; this.sum += v; this.sq += v * v; this.prod *= v; if (v < this.min) this.min = v; if (v > this.max) this.max = v; }
  }
  get(fn: PvFn): number | string {
    const n = this.nums;
    switch (fn) {
      case 'count': return this.cnt;
      case 'countNums': return n;
      case 'sum': return this.sum;
      case 'average': return n ? this.sum / n : '#DIV/0!';
      case 'max': return n ? this.max : 0;
      case 'min': return n ? this.min : 0;
      case 'product': return n ? this.prod : 0;
      case 'var': case 'stdDev': { if (n < 2) return '#DIV/0!'; const v = Math.max(0, (this.sq - (this.sum * this.sum) / n) / (n - 1)); return fn === 'var' ? v : Math.sqrt(v); }
      case 'varp': case 'stdDevp': { if (n < 1) return '#DIV/0!'; const v = Math.max(0, (this.sq - (this.sum * this.sum) / n) / n); return fn === 'varp' ? v : Math.sqrt(v); }
    }
  }
}

type Node = { id: string; v: string | number; kids: Node[]; map: Map<string, Node>; path: string[] };
const newNode = (id: string, v: string | number, path: string[]): Node => ({ id, v, kids: [], map: new Map(), path });

/** m: ô thuộc trường nào (nhãn hàng/cột, bộ lọc) hoặc trường giá trị thứ vi – cho menu chuột phải, Trường hiện hoạt */
export type PvCellOut = { r: number; c: number; v: string | number; s?: Style; m?: { f?: string; vi?: number; area?: 'rows' | 'cols' | 'filters' } };
export type PvRender = { cells: PvCellOut[]; out: Rect; /** hàng đầu tiên của báo cáo (sau vùng bộ lọc) */ top: number; /** số liệu cho PivotChart: mục hàng lá × mục cột, không gồm tổng; at = ô của nhãn, giá trị (chỉ có khi các hàng liền nhau) */ chart?: PvChart };
export type PvChart = { cats: string[]; series: { name: string; values: number[]; gaps?: number[] }[]; at?: { r0: number; r1: number; cat: number; cols: number[]; head: number } };
/** Cập nhật mọi PivotChart của một PivotTable sau khi vẽ lại báo cáo (now = tên mới nếu vừa đổi tên) */
export function syncPivotCharts(book: SheetData[], name: string, rd: PvRender, now = name) {
  if (rd.chart) for (const S of book) if (S.charts?.some((c) => c.pivot === name)) S.charts = S.charts.map((c) => (c.pivot === name ? { ...c, pivot: now, spec: { ...c.spec, cats: rd.chart!.cats, series: rd.chart!.series } } : c));
}

/** Nhãn mục (ngày/số theo định dạng nguồn do bên gọi đổi sang chữ) */
export type ItemFmt = (f: string, v: string | number) => string;

/** Tính và bố trí báo cáo. fmtItem: đổi giá trị mục sang chữ hiển thị (ngày theo định dạng nguồn…) */
export function renderPivot(p: Pivot, fmtItem: ItemFmt = (_f, v) => (v === '' ? BLANK : String(v)), own?: { defs?: TsDef[]; theme?: string[] }): PvRender {
  const c = p.cache, st = pvStyleOf(p), el = own?.defs?.find((d) => d.name === p.style)?.el;
  const fi = (f: string) => c.fields.indexOf(f);
  const nF = p.filters.length;
  const top = nF ? Math.max(p.r, nF + 1) : p.r;
  const cells: PvCellOut[] = [];
  const put = (r: number, cc: number, v: string | number, s?: Style, m?: PvCellOut['m']) => cells.push({ r, c: cc, v, ...(s ? { s } : {}), ...(m ? { m } : {}) });
  const label = (f: string, v: string | number) => (v === '' ? BLANK : groupLabel(c, f, v) ?? fmtItem(f, v));
  // --- vùng bộ lọc báo cáo (phía trên báo cáo)
  p.filters.forEach((fl, i) => {
    const hid = new Set(p.hide?.[fl.f] ?? []);
    const items = fieldItems(c, fl.f).filter((v) => !hid.has(itemId(v)));
    const all = !hid.size;
    put(top - nF - 1 + i, p.c, fl.f, { b: true, fill: st.text ? st.band : st.head }, { f: fl.f, area: 'filters' });
    put(top - nF - 1 + i, p.c + 1, all ? '(Tất cả)' : items.length === 1 ? label(fl.f, items[0]) : '(Nhiều mục)', { align: 'left' }, { f: fl.f, area: 'filters' });
  });
  // --- bản ghi sau lọc (mục ẩn của mọi trường: bộ lọc, nhãn hàng/cột, slicer)
  const hides = Object.entries(p.hide ?? {}).filter(([f, h]) => h.length && fi(f) >= 0).map(([f, h]) => [fi(f), new Set(h)] as const);
  const recs = hides.length ? c.recs.filter((r) => hides.every(([j, h]) => !h.has(itemId(r[j] ?? '')))) : c.recs;
  const rf = p.rows.filter((x) => fi(x.f) >= 0), cf = p.cols.filter((x) => fi(x.f) >= 0), vf = p.vals.filter((x) => fi(x.f) >= 0);
  const nR = rf.length, nC = cf.length, nV = vf.length;
  const empty = !nR && !nC && !nV;
  if (empty) {
    // chỗ dành sẵn như Excel: "Chọn trường trong danh sách Trường PivotTable để dựng báo cáo"
    put(top, p.c, p.name, { b: true, color: '#595959' });
    put(top + 1, p.c, 'Chọn trường trong danh sách Trường PivotTable để dựng báo cáo', { i: true, color: '#7f7f7f' });
    const minR = nF ? top - nF - 1 : top;
    return { cells, out: { r0: minR, c0: p.c, r1: top + 17, c1: p.c + 2 }, top, chart: { cats: [], series: [] } };
  }
  // --- cây hàng / cây cột và bảng tổng hợp theo mọi tiền tố đường dẫn (tổng phụ)
  const rRoot = newNode('', '', []), cRoot = newNode('', '', []);
  const aggs = new Map<string, Agg>();
  const aggOf = (k: string) => { let a = aggs.get(k); if (!a) { a = new Agg(); aggs.set(k, a); } return a; };
  const rj = rf.map((x) => fi(x.f)), cj = cf.map((x) => fi(x.f)), vj = vf.map((x) => fi(x.f));
  // trường đang nhóm đặt ở vùng Giá trị (Lớn nhất, Nhỏ nhất của ngày…): tính trên giá trị gốc, không tính trên khóa nhóm
  const vraw = vf.map((x) => c.raw?.[x.f]), at = vraw.some(Boolean) ? new Map(c.recs.map((r, i) => [r, i] as const)) : null;
  for (const rec of recs) {
    const rp: string[] = [], cp: string[] = [];
    let n = rRoot;
    rj.forEach((j) => { const v = rec[j] ?? '', id = itemId(v); rp.push(id); let k = n.map.get(id); if (!k) { k = newNode(id, v, [...rp]); n.map.set(id, k); n.kids.push(k); } n = k; });
    n = cRoot;
    cj.forEach((j) => { const v = rec[j] ?? '', id = itemId(v); cp.push(id); let k = n.map.get(id); if (!k) { k = newNode(id, v, [...cp]); n.map.set(id, k); n.kids.push(k); } n = k; });
    for (let a = 0; a <= nR; a++) {
      const rk = rp.slice(0, a).join(SEP);
      for (let b = 0; b <= nC; b++) {
        const ck = cp.slice(0, b).join(SEP);
        vj.forEach((j, vi) => aggOf(`${a}${SEP}${rk}\u0002${b}${SEP}${ck}\u0002${vi}`).add((vraw[vi] ? vraw[vi]![at!.get(rec)!] : rec[j]) ?? ''));
      }
    }
  }
  const sortTree = (n: Node, fields: PvField[], d: number) => { if (d >= fields.length) return; const dir = fields[d].sort === 'desc' ? -1 : 1; n.kids.sort((a, b) => cmpItem(a.v, b.v) * dir); n.kids.forEach((k) => sortTree(k, fields, d + 1)); };
  sortTree(rRoot, rf, 0); sortTree(cRoot, cf, 0);
  const val = (rp: string[], cp: string[], vi: number): number | string | null => {
    const a = aggs.get(`${rp.length}${SEP}${rp.join(SEP)}\u0002${cp.length}${SEP}${cp.join(SEP)}\u0002${vi}`);
    if (!a) return null;
    const v = a.get(vf[vi].fn);
    const sh = vf[vi].show ?? 'normal';
    if (sh === 'normal' || typeof v !== 'number') return v;
    const base = sh === 'pctGrand' ? val0([], [], vi) : sh === 'pctCol' ? val0([], cp, vi) : val0(rp, [], vi);
    return typeof base === 'number' && base !== 0 ? v / base : '#DIV/0!';
  };
  const val0 = (rp: string[], cp: string[], vi: number) => aggs.get(`${rp.length}${SEP}${rp.join(SEP)}\u0002${cp.length}${SEP}${cp.join(SEP)}\u0002${vi}`)?.get(vf[vi].fn) ?? null;
  const layout: PvLayout = p.layout ?? 'compact';
  const subMode = p.subtotals ?? (layout === 'tabular' ? 'bottom' : 'top');
  const grandRow = p.grandRow !== false, grandCol = p.grandCol !== false;
  const headers = p.headers !== false;
  // --- cột hiển thị (giá trị nằm ở cột như mặc định Excel)
  type Slot = { path: string[]; kind: 'item' | 'sub' | 'grand'; vi: number; node?: Node };
  const slots: Slot[] = [];
  const walkC = (n: Node, d: number) => {
    for (const k of n.kids) {
      if (d < nC - 1) { walkC(k, d + 1); if (subMode !== 'none') for (let vi = 0; vi < Math.max(1, nV); vi++) slots.push({ path: k.path, kind: 'sub', vi, node: k }); }
      else for (let vi = 0; vi < Math.max(1, nV); vi++) slots.push({ path: k.path, kind: 'item', vi, node: k });
    }
  };
  if (nC) { walkC(cRoot, 0); if (grandCol && nV) for (let vi = 0; vi < nV; vi++) slots.push({ path: [], kind: 'grand', vi }); }
  else for (let vi = 0; vi < nV; vi++) slots.push({ path: [], kind: 'grand', vi });
  // --- hàng hiển thị
  type Line = { path: string[]; kind: 'item' | 'sub' | 'grand'; depth: number; node?: Node; vals: boolean; labels?: { col: number; text: string; bold?: boolean }[] };
  const lines: Line[] = [];
  const labelCols = nR ? (layout === 'compact' ? 1 : nR) : nC ? 1 : 0;
  const walkR = (n: Node, d: number, firstOf: Node[]) => {
    n.kids.forEach((k, i) => {
      const leaf = d === nR - 1;
      const chain = i === 0 ? [...firstOf, k] : [k];
      if (layout === 'tabular') {
        if (leaf) lines.push({ path: k.path, kind: 'item', depth: d, node: k, vals: true, labels: chain.map((x) => ({ col: x.path.length - 1, text: label(rf[x.path.length - 1].f, x.v) })) });
        else walkR(k, d + 1, chain);
        if (!leaf && subMode !== 'none') lines.push({ path: k.path, kind: 'sub', depth: d, node: k, vals: true, labels: [{ col: d, text: `Tổng ${label(rf[d].f, k.v)}`, bold: true }] });
      } else {
        const col = layout === 'compact' ? 0 : d;
        lines.push({ path: k.path, kind: 'item', depth: d, node: k, vals: leaf || subMode === 'top', labels: [{ col, text: label(rf[d].f, k.v), bold: !leaf }] });
        if (!leaf) { walkR(k, d + 1, []); if (subMode === 'bottom') lines.push({ path: k.path, kind: 'sub', depth: d, node: k, vals: true, labels: [{ col, text: `Tổng ${label(rf[d].f, k.v)}`, bold: true }] }); }
      }
    });
  };
  if (nR) { walkR(rRoot, 0, []); if (grandRow && nV) lines.push({ path: [], kind: 'grand', depth: 0, vals: true, labels: [{ col: 0, text: 'Tổng Cuối', bold: true }] }); }
  else if (nV) lines.push({ path: [], kind: 'grand', depth: 0, vals: true, labels: nC ? [{ col: 0, text: nV === 1 ? valName(vf[0]) : 'Giá trị', bold: true }] : [] });
  // --- tiêu đề
  const multiV = nV > 1;
  const hRows = nC ? 1 + nC + (multiV ? 1 : 0) : 1;
  const c0 = p.c, dc = c0 + labelCols;
  const head: Style = { b: true, fill: st.head, ...(st.text ? { color: st.text } : {}) };
  const headLast: Style = { ...head, bb: 'thin' as BorderK, bbC: st.line };
  for (let hr = 0; hr < hRows; hr++) for (let k = 0; k < labelCols + slots.length; k++) put(top + hr, c0 + k, '', hr === hRows - 1 ? headLast : head);
  const setHead = (r: number, cc: number, v: string, m?: PvCellOut['m']) => { const x = cells.find((q) => q.r === r && q.c === cc); if (x) { x.v = v; if (m) x.m = m; } };
  if (nC) {
    if (nV === 1) setHead(top, c0, valName(vf[0]));
    if (headers) setHead(top, dc, 'Nhãn Cột');
    // nhãn mục cột theo từng cấp, ô tổng phụ/tổng cuối
    slots.forEach((s, k) => {
      const prev = slots[k - 1];
      if (s.kind === 'grand') { if (!prev || prev.kind !== 'grand') setHead(top + 1, dc + k, nV === 1 ? 'Tổng Cuối' : `Tổng ${valName(vf[s.vi])}`); else setHead(top + 1, dc + k, `Tổng ${valName(vf[s.vi])}`); return; }
      if (s.kind === 'sub') { const d = s.path.length - 1; setHead(top + 1 + d, dc + k, `Tổng ${label(cf[d].f, s.node!.v)}${multiV ? ' – ' + valName(vf[s.vi]) : ''}`, { f: cf[d].f, area: 'cols' }); return; }
      for (let d = 0; d < s.path.length; d++) {
        const same = prev && prev.kind === 'item' && prev.path.slice(0, d + 1).join(SEP) === s.path.slice(0, d + 1).join(SEP);
        if (!same) { let n: Node | undefined = cRoot; for (let q = 0; q <= d; q++) n = n?.map.get(s.path[q]); if (n) setHead(top + 1 + d, dc + k, label(cf[d].f, n.v), { f: cf[d].f, area: 'cols' }); }
      }
      if (multiV) setHead(top + hRows - 1, dc + k, valName(vf[s.vi]), { vi: s.vi });
    });
  } else slots.forEach((s, k) => setHead(top, dc + k, valName(vf[s.vi]), { vi: s.vi }));
  if (nR && headers) {
    if (layout === 'compact') setHead(top + hRows - 1, c0, 'Nhãn Hàng', { f: rf[0].f, area: 'rows' });
    else rf.forEach((x, d) => setHead(top + hRows - 1, c0 + d, x.f, { f: x.f, area: 'rows' }));
  }
  // --- thân báo cáo
  const fmtOf = (vi: number) => {
    const v = vf[vi];
    if (v.fmt) return v.fmt;
    if ((v.show ?? 'normal') !== 'normal') return 'percent2';
    if (v.fn === 'count' || v.fn === 'countNums') return undefined;
    return c.fmts[fi(v.f)];
  };
  lines.forEach((ln, i) => {
    const r = top + hRows + i;
    const band = p.bandRows && ln.kind === 'item' && i % 2 === 1;
    const total = ln.kind === 'grand';
    const bold = ln.kind !== 'item' || (ln.node ? ln.depth < nR - 1 : false);
    const base: Style = total ? { b: true, fill: st.head, ...(st.text ? { color: st.text } : {}), bt: 'thin', btC: st.line } : ln.kind === 'sub' ? { b: true, bt: 'thin', btC: st.line } : band ? { fill: st.band } : {};
    for (let k = 0; k < labelCols; k++) put(r, c0 + k, '', Object.keys(base).length ? { ...base } : undefined);
    ln.labels?.forEach((lb) => {
      const x = cells[cells.length - labelCols + lb.col];
      x.v = lb.text;
      if (ln.kind !== 'grand') x.m = { f: rf[layout === 'compact' ? ln.depth : lb.col]?.f, area: 'rows' };
      x.s = { ...(x.s ?? {}), ...(lb.bold || bold ? { b: true } : {}), ...(layout === 'compact' && ln.depth && ln.kind !== 'grand' ? { indent: ln.depth } : {}), align: 'left' };
    });
    slots.forEach((s, k) => {
      const v = ln.vals ? val(ln.path, s.path, s.vi) : null;
      const sub = s.kind !== 'item';
      const fmt = fmtOf(s.vi);
      const sty: Style = { ...base, ...(bold && ln.vals ? { b: true } : {}), ...(sub && !total ? { b: true } : {}), ...(p.bandCols && !total && k % 2 === 1 ? { fill: base.fill ?? st.band } : {}), ...(fmt ? { fmt } : {}) };
      put(r, dc + k, v ?? '', Object.keys(sty).length ? sty : undefined, { vi: s.vi });
    });
  });
  // kiểu tự tạo: màu, chữ, viền chỉ theo các thành phần của kiểu; căn lề, thụt lề, định dạng số giữ như trên
  if (el) {
    const g: PvGeo = { top, c0, heads: hRows, lines: lines.map((l) => (l.kind === 'item' && l.node && l.depth < nR - 1 ? 'head' : l.kind)), lc: labelCols, cols: labelCols + slots.length, grand: (k) => !!nC && slots[k]?.kind === 'grand', bandRows: p.bandRows, bandCols: p.bandCols };
    for (const x of cells) {
      const { fmt, align, indent } = x.s ?? {}, s: Style = { ...(fmt ? { fmt } : {}), ...(align ? { align } : {}), ...(indent ? { indent } : {}), ...pivotElStyle(el, g, x.r, x.c, own!.theme) };
      if (Object.keys(s).length) x.s = s; else delete x.s;
    }
  }
  const minR = nF ? top - nF - 1 : top;
  const out: Rect = { r0: minR, c0: Math.min(c0, nF ? p.c : c0), r1: Math.max(top + hRows + lines.length - 1, top), c1: Math.max(dc + slots.length - 1, c0 + (nF ? 1 : 0)) };
  // --- PivotChart: mỗi hàng lá một nhóm, mỗi cột lá (và mỗi giá trị) một chuỗi
  const chart: PvChart = { cats: [], series: [] };
  if (nV) {
    const leaf = lines.map((l, i) => ({ l, i })).filter(({ l }) => l.kind === 'item' && l.depth === nR - 1), use = leaf.length ? leaf : lines.map((l, i) => ({ l, i })).filter(({ l }) => l.kind === 'grand').slice(0, 1);
    const cs = slots.map((sl, k) => ({ sl, k })).filter(({ sl }) => (nC ? sl.kind === 'item' : true));
    const names = (root: Node, fs: PvField[], path: string[]) => { let n: Node | undefined = root; return path.map((id, d) => { n = n?.map.get(id); return n ? label(fs[d].f, n.v) : id; }).join(' '); };
    chart.cats = use.map(({ l }) => (l.path.length ? names(rRoot, rf, l.path) : nV === 1 ? valName(vf[0]) : 'Tổng'));
    chart.series = cs.map(({ sl }) => {
      const gaps: number[] = [], values = use.map(({ l }, i) => { const v = val(l.path, sl.path, sl.vi); if (typeof v !== 'number') { gaps.push(i); return 0; } return v; });
      return { name: [nC ? names(cRoot, cf, sl.path) : '', !nC || multiV ? valName(vf[sl.vi]) : ''].filter(Boolean).join(' – '), values, ...(gaps.length && gaps.length < values.length ? { gaps } : {}) };
    });
    if (nR === 1 && nC <= 1 && !(nC && multiV) && use.length) chart.at = { r0: top + hRows + use[0].i, r1: top + hRows + use[use.length - 1].i, cat: c0, cols: cs.map(({ k }) => dc + k), head: nC ? top + 1 : top };
  }
  return { cells, out, top, chart };
}

const inR = (x: Rect, r: number, c: number) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1;
const ovl = (a: Rect, b: Rect) => a.r0 <= b.r1 && b.r0 <= a.r1 && a.c0 <= b.c1 && b.c0 <= a.c1;
export const addrRC = (r: number, c: number) => { let s = '', n = c + 1; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s + (r + 1); };
const rcOf = (a: string): [number, number] => { const m = /^([A-Z]+)(\d+)$/.exec(a)!; let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return [+m[2] - 1, c - 1]; };

/** PivotTable chứa ô (r, c) của trang */
export const pivotAt = (s: SheetData, r: number, c: number) => (s.pivots ?? []).find((p) => p.out && inR(p.out, r, c));

/** Kiểm tra trước khi vẽ: chồng lên PivotTable khác (lỗi như Excel) hoặc đè lên ô có dữ liệu (hỏi thay thế) */
export function pivotClash(s: SheetData, p: Pivot, out: Rect): 'pivot' | 'data' | null {
  if ((s.pivots ?? []).some((q) => q !== p && q.name !== p.name && q.out && ovl(q.out, out))) return 'pivot';
  for (const a in s.cells) {
    const [r, c] = rcOf(a);
    if (!inR(out, r, c) || (p.out && inR(p.out, r, c))) continue;
    if (s.cells[a].v !== '' && s.cells[a].v !== undefined) return 'data';
  }
  return null;
}
/** Ghi báo cáo vào trang (S là bản nháp sửa được): xóa vùng cũ, ghi ô mới, tự giãn cột như Excel */
export function writePivot(S: SheetData, p: Pivot, rd: PvRender, measure: (t: string, b?: boolean) => number) {
  if (p.out) for (let r = p.out.r0; r <= p.out.r1; r++) for (let c = p.out.c0; c <= p.out.c1; c++) delete S.cells[addrRC(r, c)];
  for (const x of rd.cells) {
    const a = addrRC(x.r, x.c);
    const cell: Cell = { v: typeof x.v === 'number' ? String(x.v) : x.v === '' ? '' : x.v.startsWith('=') || /^[\d.,-]+$/.test(x.v) ? `'${x.v}` : x.v };
    if (x.s) cell.s = x.s;
    if (cell.v === '' && !cell.s) continue;
    S.cells[a] = cell;
  }
  p.out = rd.out;
  // tự giãn độ rộng cột theo nội dung (Tùy chọn PivotTable › Tự khớp độ rộng cột khi cập nhật – mặc định bật)
  const w: Record<number, number> = {};
  for (const x of rd.cells) {
    if (x.v === '' || x.r < rd.top) continue;
    const t = typeof x.v === 'number' ? (Math.abs(x.v) >= 1000 ? x.v.toLocaleString('vi-VN') : String(Math.round(x.v * 100) / 100)) : x.v;
    const need = measure(t, !!x.s?.b) + 14 + (x.s?.indent ?? 0) * 10;
    w[x.c] = Math.max(w[x.c] ?? 0, need);
  }
  S.colW = { ...(S.colW ?? {}) };
  for (const [c, px] of Object.entries(w)) S.colW[+c] = Math.min(360, Math.max(64, Math.ceil(px)));
  const i = (S.pivots ??= []).findIndex((q) => q.name === p.name);
  if (i >= 0) S.pivots[i] = p; else S.pivots.push(p);
}
/** Gỡ PivotTable: xóa ô báo cáo, slicer nối với nó */
export function removePivot(S: SheetData, name: string) {
  const p = S.pivots?.find((q) => q.name === name); if (!p) return;
  if (p.out) for (let r = p.out.r0; r <= p.out.r1; r++) for (let c = p.out.c0; c <= p.out.c1; c++) delete S.cells[addrRC(r, c)];
  S.pivots = S.pivots!.filter((q) => q.name !== name);
  if (!S.pivots.length) delete S.pivots;
}

/** Tên PivotTable mới không trùng trong sổ: PivotTable1, PivotTable2… */
export function newPivotName(book: SheetData[]): string {
  const used = new Set(book.flatMap((s) => [...(s.pivots ?? []).map((p) => p.name.toLowerCase()), ...(s.charts ?? []).flatMap((c) => (c.pivot ? [c.pivot.toLowerCase()] : []))])); // tên biểu đồ còn nhắc tới thì không dùng lại
  let n = 1; while (used.has(`pivottable${n}`)) n++;
  return `PivotTable${n}`;
}

/** Thêm trường vào vùng như Excel khi bấm hộp kiểm: số → Giá trị (Tổng), còn lại → Hàng */
export function addField(p: Pivot, f: string, area?: 'rows' | 'cols' | 'vals' | 'filters', at?: number) {
  removeField(p, f, area === 'vals' ? 'vals' : undefined);
  const a = area ?? (defaultFn(p.cache, f) === 'sum' ? 'vals' : 'rows');
  if (a === 'vals') { const v: PvVal = { f, fn: defaultFn(p.cache, f) }; p.vals.splice(at ?? p.vals.length, 0, v); }
  else p[a].splice(at ?? p[a].length, 0, { f });
}
/** Bỏ trường khỏi các vùng (only = chỉ vùng đó; với Giá trị: bỏ mọi lần dùng) */
export function removeField(p: Pivot, f: string, keepVals?: 'vals') {
  p.rows = p.rows.filter((x) => x.f !== f); p.cols = p.cols.filter((x) => x.f !== f); p.filters = p.filters.filter((x) => x.f !== f);
  if (!keepVals) p.vals = p.vals.filter((x) => x.f !== f);
}
export const inUse = (p: Pivot, f: string) => p.rows.some((x) => x.f === f) || p.cols.some((x) => x.f === f) || p.filters.some((x) => x.f === f) || p.vals.some((x) => x.f === f);
