/* L7 (P2): Sparkline như Excel cho Windows – biểu đồ nhỏ trong một ô: Đường, Cột, Thắng/Thua.
   Mô hình theo nhóm (sparklineGroup của Excel): cùng kiểu, màu, điểm hiện, trục; mỗi sparkline = ô vị trí + vùng dữ liệu.
   Ghi/đọc XLSX qua phần mở rộng x14:sparklineGroups trong extLst của worksheet. */
import type { Rect } from './model';

export type SparkType = 'line' | 'column' | 'stacked';
export type SparkItem = { r: number; c: number; /** vùng dữ liệu: Trang!A2:E2 (có thể không có tên trang = trang chứa sparkline) */ src: string };
export type SparkColors = { series: string; negative: string; axis: string; markers: string; first: string; last: string; high: string; low: string };
export type SparkAxis = 'individual' | 'group' | 'custom';
export type SparkGroup = {
  id: string;
  type: SparkType;
  items: SparkItem[];
  colors: SparkColors;
  /** điểm hiện (Hiện: Điểm cao/thấp/âm/đầu/cuối, Đánh dấu) */
  high?: boolean; low?: boolean; negative?: boolean; first?: boolean; last?: boolean; markers?: boolean;
  /** độ dày đường (pt), mặc định 0,75 */
  weight?: number;
  /** ô trống: gap = khoảng trống, zero = số không, span = nối điểm */
  empty?: 'gap' | 'zero' | 'span';
  /** hiện dữ liệu trong hàng và cột ẩn */
  hidden?: boolean;
  /** hiện trục ngang (tại 0) */
  axis?: boolean;
  rtl?: boolean;
  minType?: SparkAxis; maxType?: SparkAxis; min?: number; max?: number;
};

export const SPARK_TYPE_LABEL: Record<SparkType, string> = { line: 'Đường', column: 'Cột', stacked: 'Thắng/Thua' };

const mix = (hex: string, t: number) => {
  // t > 0: sáng hơn (về trắng), t < 0: tối hơn (về đen) – như tint của Excel
  const n = parseInt(hex.slice(1), 16); const ch = [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  const out = ch.map((v) => Math.round(t >= 0 ? v + (255 - v) * t : v * (1 + t)));
  return '#' + out.map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
};
const ACCENTS: [string, string][] = [['#4472C4', 'Nhấn 1'], ['#ED7D31', 'Nhấn 2'], ['#A5A5A5', 'Nhấn 3'], ['#FFC000', 'Nhấn 4'], ['#5B9BD5', 'Nhấn 5'], ['#70AD47', 'Nhấn 6']];
/** Thư viện kiểu sparkline (như Excel: theo màu nhấn, đậm 50% / đậm 25% / gốc / sáng 40%) */
export const SPARK_STYLES: { id: string; label: string; colors: SparkColors }[] = [
  ...ACCENTS.map(([a, n], i) => ({ id: `d50-${i}`, label: `Kiểu sparkline ${n}, đậm 50%`, colors: { series: mix(a, -0.5), negative: ACCENTS[(i + 1) % 6][0], axis: '#000000', markers: mix(a, -0.5), first: mix(a, 0.4), last: mix(a, 0.4), high: a, low: a } })),
  ...ACCENTS.map(([a, n], i) => ({ id: `d25-${i}`, label: `Kiểu sparkline ${n}, đậm 25%`, colors: { series: mix(a, -0.25), negative: mix(a, -0.5), axis: '#000000', markers: mix(a, -0.25), first: mix(a, 0.4), last: mix(a, 0.4), high: mix(a, -0.5), low: mix(a, -0.5) } })),
  ...ACCENTS.map(([a, n], i) => ({ id: `n-${i}`, label: `Kiểu sparkline ${n}`, colors: { series: a, negative: mix(a, -0.5), axis: '#000000', markers: mix(a, -0.5), first: mix(a, -0.5), last: mix(a, -0.5), high: mix(a, -0.5), low: mix(a, -0.5) } })),
  ...ACCENTS.map(([a, n], i) => ({ id: `l40-${i}`, label: `Kiểu sparkline ${n}, sáng 40%`, colors: { series: mix(a, 0.4), negative: a, axis: '#000000', markers: mix(a, -0.25), first: a, last: a, high: mix(a, -0.25), low: mix(a, -0.25) } })),
];
export const SPARK_DEFAULT = SPARK_STYLES[0].colors;

export const sparkAt = (groups: SparkGroup[] | undefined, r: number, c: number): { g: SparkGroup; i: number } | null => {
  for (const g of groups ?? []) { const i = g.items.findIndex((x) => x.r === r && x.c === c); if (i >= 0) return { g, i }; }
  return null;
};
export const groupRect = (g: SparkGroup): Rect => ({ r0: Math.min(...g.items.map((x) => x.r)), c0: Math.min(...g.items.map((x) => x.c)), r1: Math.max(...g.items.map((x) => x.r)), c1: Math.max(...g.items.map((x) => x.c)) });

/** chia vùng dữ liệu cho các ô vị trí (như hộp Tạo Sparkline của Excel): vị trí là một hàng/cột n ô; dữ liệu có n hàng hoặc n cột.
    Trả về vùng dữ liệu của từng sparkline, hoặc thông báo lỗi. */
export function splitData(data: Rect, loc: Rect): Rect[] | string {
  const lr = loc.r1 - loc.r0 + 1, lc = loc.c1 - loc.c0 + 1;
  if (lr > 1 && lc > 1) return 'Tham chiếu vị trí không hợp lệ vì các ô không nằm trong cùng một cột hoặc một hàng. Hãy chọn các ô cùng nằm trong một cột hoặc một hàng.';
  const n = lr * lc, dr = data.r1 - data.r0 + 1, dc = data.c1 - data.c0 + 1;
  // một sparkline: cả vùng dữ liệu (một hàng hoặc một cột)
  if (n === 1) return dr > 1 && dc > 1 ? 'Phạm vi dữ liệu không hợp lệ: một sparkline chỉ dùng một hàng hoặc một cột dữ liệu.' : [data];
  const byRows = () => Array.from({ length: dr }, (_, i) => ({ r0: data.r0 + i, r1: data.r0 + i, c0: data.c0, c1: data.c1 }));
  const byCols = () => Array.from({ length: dc }, (_, i) => ({ r0: data.r0, r1: data.r1, c0: data.c0 + i, c1: data.c0 + i }));
  // vị trí dọc (một cột): ưu tiên mỗi hàng dữ liệu một sparkline; vị trí ngang: ưu tiên mỗi cột
  if (lc === 1) { if (dr === n) return byRows(); if (dc === n) return byCols(); }
  else { if (dc === n) return byCols(); if (dr === n) return byRows(); }
  return 'Kích thước tham chiếu dữ liệu không hợp lệ: số hàng hoặc số cột dữ liệu phải bằng số ô vị trí.';
}

export type SparkPoint = number | null;
/** Hình vẽ một sparkline trong ô w×h (px): trả về danh sách phần tử SVG đơn giản để React vẽ */
export type SparkShape =
  | { k: 'path'; d: string; stroke: string; w: number }
  | { k: 'rect'; x: number; y: number; w: number; h: number; fill: string }
  | { k: 'dot'; x: number; y: number; r: number; fill: string }
  | { k: 'axis'; y: number; stroke: string };

export function sparkShapes(g: SparkGroup, vals: SparkPoint[], w: number, h: number, range?: { min: number; max: number }): SparkShape[] {
  const pad = 3;
  const v = g.rtl ? [...vals].reverse() : vals;
  const pts = v.map((x) => (x === null && g.empty === 'zero' ? 0 : x));
  const nums = pts.filter((x): x is number => x !== null);
  if (!nums.length) return [];
  const out: SparkShape[] = [];
  const C = g.colors;
  const n = pts.length;
  if (g.type === 'stacked') {
    const bw = (w - pad * 2) / n, mid = h / 2;
    pts.forEach((x, i) => {
      if (x === null || x === 0) return;
      const fill = x < 0 ? (g.negative ? C.negative : C.series) : C.series;
      const fx = (k: keyof SparkColors | null) => (k ? C[k] : fill);
      let col: keyof SparkColors | null = null;
      if (g.first && i === 0) col = 'first'; if (g.last && i === n - 1) col = 'last';
      out.push({ k: 'rect', x: pad + i * bw + bw * 0.1, y: x > 0 ? pad : mid + 1, w: Math.max(1, bw * 0.8), h: mid - pad - 1, fill: fx(col) });
    });
    if (g.axis) out.push({ k: 'axis', y: mid, stroke: C.axis });
    return out;
  }
  let lo = range?.min ?? Math.min(...nums), hi = range?.max ?? Math.max(...nums);
  if (g.type === 'column') { if (g.minType !== 'custom' && lo > 0) lo = 0; if (g.maxType !== 'custom' && hi < 0) hi = 0; }
  if (hi === lo) { hi += 1; lo -= g.type === 'column' ? 0 : 1; }
  const Y = (x: number) => pad + (h - pad * 2) * (1 - (Math.min(hi, Math.max(lo, x)) - lo) / (hi - lo));
  const iHigh = g.high ? pts.indexOf(Math.max(...nums)) : -1, iLow = g.low ? pts.indexOf(Math.min(...nums)) : -1;
  const iFirst = pts.findIndex((x) => x !== null), iLast = n - 1 - [...pts].reverse().findIndex((x) => x !== null);
  const special = (i: number, x: number): string | null => {
    if (g.high && i === iHigh) return C.high;
    if (g.low && i === iLow) return C.low;
    if (g.first && i === iFirst) return C.first;
    if (g.last && i === iLast) return C.last;
    if (g.negative && x < 0) return C.negative;
    return null;
  };
  if (g.type === 'column') {
    const bw = (w - pad * 2) / n, y0 = Y(Math.max(lo, Math.min(hi, 0)));
    pts.forEach((x, i) => {
      if (x === null) return;
      const y = Y(x);
      out.push({ k: 'rect', x: pad + i * bw + bw * 0.1, y: Math.min(y, y0), w: Math.max(1, bw * 0.8), h: Math.max(1, Math.abs(y0 - y)), fill: special(i, x) ?? C.series });
    });
    if (g.axis && lo < 0 && hi > 0) out.push({ k: 'axis', y: y0, stroke: C.axis });
    return out;
  }
  // đường
  const X = (i: number) => (n === 1 ? w / 2 : pad + ((w - pad * 2) * i) / (n - 1));
  let d = '', pen = false;
  pts.forEach((x, i) => {
    if (x === null) { if (g.empty !== 'span') pen = false; return; }
    d += `${pen ? 'L' : 'M'}${X(i).toFixed(1)},${Y(x).toFixed(1)}`; pen = true;
  });
  if (g.axis && lo < 0 && hi > 0) out.push({ k: 'axis', y: Y(0), stroke: C.axis });
  const lw = Math.max(0.5, (g.weight ?? 0.75) * 4 / 3);
  out.push({ k: 'path', d, stroke: C.series, w: lw });
  pts.forEach((x, i) => {
    if (x === null) return;
    const sp = special(i, x);
    if (sp) out.push({ k: 'dot', x: X(i), y: Y(x), r: Math.max(1.8, lw + 0.8), fill: sp });
    else if (g.markers) out.push({ k: 'dot', x: X(i), y: Y(x), r: Math.max(1.5, lw + 0.5), fill: C.markers });
  });
  return out;
}

/** min/max chung của nhóm (Như nhau cho mọi sparkline / Giá trị tùy chỉnh) */
export function groupRange(g: SparkGroup, all: SparkPoint[][]): { min: number; max: number } | undefined {
  if ((g.minType ?? 'individual') === 'individual' && (g.maxType ?? 'individual') === 'individual') return undefined;
  const nums = all.flat().filter((x): x is number => x !== null);
  if (!nums.length) return undefined;
  const min = g.minType === 'custom' ? g.min ?? 0 : g.minType === 'group' ? Math.min(...nums) : NaN;
  const max = g.maxType === 'custom' ? g.max ?? 0 : g.maxType === 'group' ? Math.max(...nums) : NaN;
  return { min: Number.isNaN(min) ? Math.min(...nums) : min, max: Number.isNaN(max) ? Math.max(...nums) : max };
}

// ---------- XLSX (x14:sparklineGroups) ----------
export const SPARK_EXT_URI = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const argb = (hex: string) => 'FF' + hex.replace('#', '').toUpperCase();
const COLOR_ORDER: [keyof SparkColors, string][] = [['series', 'colorSeries'], ['negative', 'colorNegative'], ['axis', 'colorAxis'], ['markers', 'colorMarkers'], ['first', 'colorFirst'], ['last', 'colorLast'], ['high', 'colorHigh'], ['low', 'colorLow']];

/** phần mở rộng <ext> chứa mọi nhóm sparkline của trang; `qualify` thêm tên trang vào vùng dữ liệu không có tên trang */
export function sparkExtXml(groups: SparkGroup[], qualify: (src: string) => string, ref: (r: number, c: number) => string): string {
  if (!groups.length) return '';
  const gx = groups.map((g) => {
    const a: string[] = [];
    if (g.minType === 'custom' && g.min !== undefined) a.push(`manualMin="${g.min}"`);
    if (g.maxType === 'custom' && g.max !== undefined) a.push(`manualMax="${g.max}"`);
    if (g.weight !== undefined && g.weight !== 0.75) a.push(`lineWeight="${g.weight}"`);
    if (g.type !== 'line') a.push(`type="${g.type}"`);
    a.push(`displayEmptyCellsAs="${g.empty ?? 'gap'}"`);
    if (g.markers) a.push('markers="1"'); if (g.high) a.push('high="1"'); if (g.low) a.push('low="1"'); if (g.first) a.push('first="1"'); if (g.last) a.push('last="1"'); if (g.negative) a.push('negative="1"');
    if (g.axis) a.push('displayXAxis="1"'); if (g.hidden) a.push('displayHidden="1"');
    if (g.minType && g.minType !== 'individual') a.push(`minAxisType="${g.minType}"`);
    if (g.maxType && g.maxType !== 'individual') a.push(`maxAxisType="${g.maxType}"`);
    if (g.rtl) a.push('rightToLeft="1"');
    const cols = COLOR_ORDER.map(([k, t]) => `<x14:${t} rgb="${argb(g.colors[k])}"/>`).join('');
    const items = g.items.map((x) => `<x14:sparkline><xm:f>${esc(qualify(x.src))}</xm:f><xm:sqref>${ref(x.r, x.c)}</xm:sqref></x14:sparkline>`).join('');
    return `<x14:sparklineGroup ${a.join(' ')}>${cols}<x14:sparklines>${items}</x14:sparklines></x14:sparklineGroup>`;
  });
  return `<ext uri="${SPARK_EXT_URI}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${gx.join('')}</x14:sparklineGroups></ext>`;
}

/** đọc các nhóm sparkline từ worksheet (phần tử x14:sparklineGroups) */
export function readSparkGroups(ws: Element, color: (el: Element | null) => string | undefined, cellOf: (a: string) => [number, number] | null): SparkGroup[] {
  const out: SparkGroup[] = [];
  const all = Array.from(ws.getElementsByTagNameNS('*', 'sparklineGroup'));
  all.forEach((el, gi) => {
    const at = (n: string) => el.getAttribute(n) ?? undefined;
    const on = (n: string) => at(n) === '1' || at(n) === 'true';
    const kid = (n: string) => Array.from(el.children).find((k) => k.localName === n) ?? null;
    const colors = { ...SPARK_DEFAULT };
    COLOR_ORDER.forEach(([k, t]) => { const c = color(kid(t)); if (c) colors[k] = c; });
    const items: SparkItem[] = [];
    Array.from(el.getElementsByTagNameNS('*', 'sparkline')).forEach((s) => {
      const f = Array.from(s.children).find((k) => k.localName === 'f')?.textContent?.trim() ?? '';
      const sq = Array.from(s.children).find((k) => k.localName === 'sqref')?.textContent?.trim() ?? '';
      const rc = cellOf(sq);
      if (rc && f) items.push({ r: rc[0], c: rc[1], src: f });
    });
    if (!items.length) return;
    const t = at('type');
    const ax = (v?: string): SparkAxis | undefined => (v === 'group' || v === 'custom' ? v : undefined);
    const e = at('displayEmptyCellsAs');
    out.push({
      id: `spk${gi + 1}`, type: t === 'column' || t === 'stacked' ? t : 'line', items, colors,
      ...(on('high') ? { high: true } : {}), ...(on('low') ? { low: true } : {}), ...(on('negative') ? { negative: true } : {}),
      ...(on('first') ? { first: true } : {}), ...(on('last') ? { last: true } : {}), ...(on('markers') ? { markers: true } : {}),
      ...(at('lineWeight') ? { weight: +at('lineWeight')! } : {}),
      empty: e === 'zero' || e === 'span' ? e : 'gap',
      ...(on('displayHidden') ? { hidden: true } : {}), ...(on('displayXAxis') ? { axis: true } : {}), ...(on('rightToLeft') ? { rtl: true } : {}),
      ...(ax(at('minAxisType')) ? { minType: ax(at('minAxisType')) } : {}), ...(ax(at('maxAxisType')) ? { maxType: ax(at('maxAxisType')) } : {}),
      ...(at('manualMin') ? { min: +at('manualMin')! } : {}), ...(at('manualMax') ? { max: +at('manualMax')! } : {}),
    });
  });
  return out;
}
