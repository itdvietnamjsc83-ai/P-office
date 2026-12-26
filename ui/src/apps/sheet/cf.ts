/* Định dạng có điều kiện (Sheet) theo Excel: các loại quy tắc, định dạng mẫu, thanh dữ liệu, thang màu, bộ biểu tượng,
   đánh giá theo ô (tính sẵn thống kê mỗi quy tắc một lần), mô tả quy tắc cho Quản lý quy tắc.
   Dùng chung cho lưới (Sheet.tsx) và bản in (print.ts). */
import type { CF, CfFmt, CfVo, Rect, Cell } from './model';
import { cellsExtent } from './model';
import { parseEntry } from './entry';
import { addr, colName, evaluate, parseDate, fromSerial, getValue, parseAddr, shiftFormula, toSerial, type Book } from '../formula';

/** Giá trị gõ trong quy tắc hiểu như gõ vào ô: 80% → 0,8; 1.500,5 → 1500,5; 31/12/2024 → ngày; còn lại là chữ */
export function cfValue(s: string): number | string {
  const t = s.trim(); if (t === '' || !isNaN(+t)) return t === '' ? '' : +t;
  const v = parseEntry(t).v, d = parseDate(v); return d ?? (v !== '' && !isNaN(+v) ? +v : t);
}
/* ---------- định dạng mẫu như hộp thoại "Lớn hơn…" của Excel ---------- */
export const CF_PRESETS: { id: string; label: string; fmt: CfFmt }[] = [
  { id: 'lightRed', label: 'Nền đỏ nhạt, chữ đỏ đậm', fmt: { fill: '#FFC7CE', color: '#9C0006' } },
  { id: 'yellow', label: 'Nền vàng, chữ vàng đậm', fmt: { fill: '#FFEB9C', color: '#9C5700' } },
  { id: 'green', label: 'Nền xanh lá, chữ xanh đậm', fmt: { fill: '#C6EFCE', color: '#006100' } },
  { id: 'redFill', label: 'Nền đỏ nhạt', fmt: { fill: '#FFC7CE' } },
  { id: 'redText', label: 'Chữ đỏ', fmt: { color: '#9C0006' } },
  { id: 'redBorder', label: 'Viền đỏ', fmt: { border: '#9C0006' } },
];
export const presetOf = (f?: CfFmt) => CF_PRESETS.find((p) => JSON.stringify(p.fmt) === JSON.stringify(f ?? {}))?.id ?? 'custom';
/** Định dạng mặc định của quy tắc cũ (trước khi có fmt): Lớn hơn/trùng lặp đỏ nhạt, Nhỏ hơn vàng */
export const fmtOfRule = (x: CF): CfFmt | undefined => x.fmt ?? (x.type === 'lt' ? CF_PRESETS[1].fmt : CF_PRESETS[0].fmt);

/* ---------- thanh dữ liệu, thang màu, bộ biểu tượng có sẵn (màu theo Excel) ---------- */
export const BAR_COLORS: [string, string][] = [['#638EC6', 'Xanh dương'], ['#63C384', 'Xanh lá'], ['#FF555A', 'Đỏ'], ['#FFB628', 'Cam'], ['#008AEF', 'Xanh da trời'], ['#D6007B', 'Tím']];
/** màu theo thứ tự giá trị nhỏ nhất → (giữa) → lớn nhất; tên theo Excel (màu của giá trị lớn nhất đứng trước) */
export const SCALES: { name: string; colors: string[] }[] = [
  { name: 'Xanh lá – Vàng – Đỏ', colors: ['#F8696B', '#FFEB84', '#63BE7B'] },
  { name: 'Đỏ – Vàng – Xanh lá', colors: ['#63BE7B', '#FFEB84', '#F8696B'] },
  { name: 'Xanh lá – Trắng – Đỏ', colors: ['#F8696B', '#FCFCFF', '#63BE7B'] },
  { name: 'Đỏ – Trắng – Xanh lá', colors: ['#63BE7B', '#FCFCFF', '#F8696B'] },
  { name: 'Xanh dương – Trắng – Đỏ', colors: ['#F8696B', '#FCFCFF', '#5A8AC6'] },
  { name: 'Đỏ – Trắng – Xanh dương', colors: ['#5A8AC6', '#FCFCFF', '#F8696B'] },
  { name: 'Trắng – Đỏ', colors: ['#F8696B', '#FCFCFF'] },
  { name: 'Đỏ – Trắng', colors: ['#FCFCFF', '#F8696B'] },
  { name: 'Xanh lá – Trắng', colors: ['#FCFCFF', '#63BE7B'] },
  { name: 'Trắng – Xanh lá', colors: ['#63BE7B', '#FCFCFF'] },
  { name: 'Xanh lá – Vàng', colors: ['#FFEF9C', '#63BE7B'] },
  { name: 'Vàng – Xanh lá', colors: ['#63BE7B', '#FFEF9C'] },
];
export const ICON_SETS: { group: string; sets: { id: string; name: string }[] }[] = [
  { group: 'Chỉ hướng', sets: [{ id: '3Arrows', name: '3 mũi tên (màu)' }, { id: '3ArrowsGray', name: '3 mũi tên (xám)' }, { id: '4Arrows', name: '4 mũi tên (màu)' }, { id: '4ArrowsGray', name: '4 mũi tên (xám)' }, { id: '5Arrows', name: '5 mũi tên (màu)' }, { id: '5ArrowsGray', name: '5 mũi tên (xám)' }] },
  { group: 'Hình', sets: [{ id: '3TrafficLights1', name: '3 đèn giao thông (không viền)' }, { id: '3TrafficLights2', name: '3 đèn giao thông (có viền)' }, { id: '3Signs', name: '3 biển báo' }, { id: '4TrafficLights', name: '4 đèn giao thông' }, { id: '4RedToBlack', name: 'Đỏ tới đen' }] },
  { group: 'Chỉ báo', sets: [{ id: '3Symbols', name: '3 ký hiệu (có vòng tròn)' }, { id: '3Symbols2', name: '3 ký hiệu (không vòng tròn)' }, { id: '3Flags', name: '3 lá cờ' }] },
  { group: 'Xếp hạng', sets: [{ id: '4Rating', name: '4 mức xếp hạng' }, { id: '5Quarters', name: '5 phần tư' }, { id: '5Rating', name: '5 mức xếp hạng' }] },
];
export const iconCount = (set: string) => Number(set[0]) || 3;
const G = '#00B050', Y = '#FFC000', R = '#C00000', GR = '#808080';
/** SVG một biểu tượng của bộ (idx 0 = nhóm thấp nhất … n-1 = cao nhất), 12×12 */
export function cfIconSvg(set: string, idx: number): string {
  const n = iconCount(set);
  const s = (body: string) => `<svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true">${body}</svg>`;
  const arrow = (deg: number, col: string) => s(`<g transform="rotate(${deg} 6 6)"><path d="M6 1.2 L10.4 6 H7.6 V10.8 H4.4 V6 H1.6 Z" fill="${col}"/></g>`);
  const dot = (col: string, rim = false) => s(`${rim ? '<rect x="0.5" y="0.5" width="11" height="11" rx="2.5" fill="#222"/>' : ''}<circle cx="6" cy="6" r="${rim ? 4.2 : 5}" fill="${col}"/>`);
  if (/Arrows/.test(set)) {
    const gray = /Gray/.test(set);
    const degs = n === 3 ? [180, 90, 0] : n === 4 ? [180, 135, 45, 0] : [180, 135, 90, 45, 0];
    const cols = gray ? degs.map(() => GR) : n === 3 ? [R, Y, G] : n === 4 ? [R, Y, Y, G] : [R, Y, Y, Y, G];
    return arrow(degs[idx], cols[idx]);
  }
  if (set === '3TrafficLights1' || set === '3TrafficLights2') return dot([R, Y, G][idx], set.endsWith('2'));
  if (set === '4TrafficLights') return dot(['#222', R, Y, G][idx]);
  if (set === '4RedToBlack') return dot(['#222', '#808080', '#F4A3A3', R][idx]);
  if (set === '3Signs') return [s(`<path d="M6 1 L11 6 L6 11 L1 6 Z" fill="${R}"/>`), s(`<path d="M6 1 L11.2 10.5 H0.8 Z" fill="${Y}"/>`), s(`<circle cx="6" cy="6" r="5" fill="${G}"/>`)][idx];
  if (set === '3Symbols') return [s(`<circle cx="6" cy="6" r="5.5" fill="${R}"/><path d="M3.8 3.8 L8.2 8.2 M8.2 3.8 L3.8 8.2" stroke="#fff" stroke-width="1.6"/>`), s(`<circle cx="6" cy="6" r="5.5" fill="${Y}"/><path d="M6 2.8 V6.8" stroke="#fff" stroke-width="1.6"/><circle cx="6" cy="8.8" r="0.9" fill="#fff"/>`), s(`<circle cx="6" cy="6" r="5.5" fill="${G}"/><path d="M3.3 6.2 L5.2 8 L8.8 4" stroke="#fff" stroke-width="1.6" fill="none"/>`)][idx];
  if (set === '3Symbols2') return [s(`<path d="M2.5 2.5 L9.5 9.5 M9.5 2.5 L2.5 9.5" stroke="${R}" stroke-width="2.2"/>`), s(`<path d="M6 1 V7.4" stroke="${Y}" stroke-width="2.4"/><circle cx="6" cy="10" r="1.3" fill="${Y}"/>`), s(`<path d="M1.8 6.4 L4.8 9.2 L10.4 2.8" stroke="${G}" stroke-width="2.2" fill="none"/>`)][idx];
  if (set === '3Flags') return s(`<path d="M2.5 1 V11" stroke="#555" stroke-width="1"/><path d="M3 1.5 H10 L8.2 4 L10 6.5 H3 Z" fill="${[R, Y, G][idx]}"/>`);
  if (set === '4Rating' || set === '5Rating') {
    const bars = n - 1, on = idx; // 0..n-1 vạch được tô
    return s(Array.from({ length: bars }, (_, k) => { const h = 3 + (8 * (k + 1)) / bars; return `<rect x="${1 + k * (10 / bars)}" y="${11 - h}" width="${10 / bars - 1}" height="${h}" fill="${k < on ? '#1F6FBF' : '#C9D3DE'}"/>`; }).join(''));
  }
  if (set === '5Quarters') {
    const q = idx / 4; // 0, 1/4, … 1 (ô đầy)
    const a = q * 2 * Math.PI, x = 6 + 5 * Math.sin(a), y = 6 - 5 * Math.cos(a);
    const pie = q >= 1 ? '<circle cx="6" cy="6" r="5" fill="#222"/>' : q > 0 ? `<path d="M6 6 V1 A5 5 0 ${q > 0.5 ? 1 : 0} 1 ${x.toFixed(2)} ${y.toFixed(2)} Z" fill="#222"/>` : '';
    return s(`<circle cx="6" cy="6" r="5" fill="#fff" stroke="#222" stroke-width="1"/>${pie}`);
  }
  return dot([R, Y, G][Math.min(idx, 2)]);
}

/* ---------- đánh giá ---------- */
export type CV = number | string | boolean | { err: string };
const isErr = (v: CV): v is { err: string } => typeof v === 'object' && v !== null;
const lc = (v: CV) => (isErr(v) ? v.err : String(v)).toLowerCase();
export const areasOf = (x: CF): Rect[] => [x, ...(x.more ?? [])];
const inR = (r: number, c: number, x: Rect) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1;
export const ruleHas = (x: CF, r: number, c: number) => areasOf(x).some((a) => inR(r, c, a));
export const ruleTouches = (x: CF, s: Rect) => areasOf(x).some((a) => a.r0 <= s.r1 && a.r1 >= s.r0 && a.c0 <= s.c1 && a.c1 >= s.c0);
export type CfStyle = { fill?: string; color?: string; b?: boolean; i?: boolean; u?: boolean; s?: boolean; border?: string; bar?: { pct: number; color: string; solid: boolean }; icon?: string; hideValue?: boolean };
type Prep = { x: CF; nums: number[]; min: number; max: number; avg: number; mid: number; thr?: number; counts?: Map<string, number>; pts: number[]; operand: (s: string | undefined, r: number, c: number) => CV };
/** expr(f, r, c, r0, c0): tính công thức f viết cho ô góc trên trái (r0, c0) của vùng, dời tham chiếu tương đối tới ô (r, c) như Excel */
export interface CfCtx { get: (r: number, c: number) => CV; expr?: (f: string, r: number, c: number, r0: number, c0: number) => CV; extent: [number, number] }

function mixHex(a: string, b: string, t: number) {
  const pa = [1, 3, 5].map((i) => parseInt(a.slice(i, i + 2), 16)), pb = [1, 3, 5].map((i) => parseInt(b.slice(i, i + 2), 16));
  return '#' + pa.map((x, i) => Math.round(x + (pb[i] - x) * Math.max(0, Math.min(1, t))).toString(16).padStart(2, '0')).join('');
}
export const lighten = (c: string, t: number) => mixHex(c, '#FFFFFF', t);
export const mixColor = mixHex;
const pctile = (sorted: number[], p: number) => { if (!sorted.length) return 0; const k = (sorted.length - 1) * p, f = Math.floor(k); return sorted[f] + ((sorted[Math.ceil(k)] ?? sorted[f]) - sorted[f]) * (k - f); };

/** mốc mặc định như Excel: thang 2 màu thấp nhất/cao nhất, 3 màu thêm phân vị 50; thanh dữ liệu thấp nhất/cao nhất; biểu tượng theo phần trăm */
export function defaultVo(x: CF): CfVo[] {
  if (x.type === 'scale') return (x.colors?.length ?? 3) === 2 ? [{ t: 'min' }, { t: 'max' }] : [{ t: 'min' }, { t: 'percentile', v: '50' }, { t: 'max' }];
  if (x.type === 'bar') return [{ t: 'min' }, { t: 'max' }];
  if (x.type === 'icons') { const n = iconCount(x.iconSet ?? '3Arrows'); const th = x.thresholds?.length === n ? x.thresholds : Array.from({ length: n }, (_, k) => Math.round((100 * k) / n)); return th.map((v) => ({ t: 'percent', v: String(v) })); }
  return [];
}
/** ngữ cảnh tính của một trang tính: giá trị ô (lỗi → {err}), công thức dời theo ô, phạm vi có dữ liệu */
export function cfContext(book: Book, si: number, cells: Record<string, Cell>): CfCtx {
  const e = cellsExtent(cells);
  const errOf = (err: unknown) => ({ err: err instanceof Error && err.message ? err.message : '#VALUE!' });
  const get = (r: number, c: number): CV => { try { return getValue(book, si, addr(r, c)); } catch (err) { return errOf(err); } };
  const expr = (f: string, r: number, c: number, r0: number, c0: number): CV => {
    try { return evaluate(shiftFormula('=' + f, r - r0, c - c0).slice(1), book, si, new Set(), addr(r, c)); } catch (err) { return errOf(err); }
  };
  return { get, expr, extent: [Math.max(0, e.all[0]), Math.max(0, e.all[1])] };
}
/** Tính sẵn số liệu mỗi quy tắc (min/max/trung bình/ngưỡng top N/đếm trùng) – một lần cho mỗi phiên bản sổ */
export function prepareCf(rules: CF[], ctx: CfCtx): Prep[] {
  const [maxR, maxC] = ctx.extent;
  return rules.map((x) => {
    const needNums = ['bar', 'scale', 'icons', 'top', 'bottom', 'above', 'below'].includes(x.type);
    const nums: number[] = []; let counts: Map<string, number> | undefined;
    if (needNums || x.type === 'dup' || x.type === 'uniq') {
      if (x.type === 'dup' || x.type === 'uniq') counts = new Map();
      for (const a of areasOf(x)) for (let r = a.r0; r <= Math.min(a.r1, maxR); r++) for (let c = a.c0; c <= Math.min(a.c1, maxC); c++) {
        const v = ctx.get(r, c);
        if (counts) { if (v !== '' && !isErr(v)) counts.set(lc(v), (counts.get(lc(v)) ?? 0) + 1); }
        else if (typeof v === 'number') nums.push(v);
      }
    }
    nums.sort((a, b) => a - b);
    const min = nums[0] ?? 0, max = nums[nums.length - 1] ?? 0, avg = nums.length ? nums.reduce((s, v) => s + v, 0) / nums.length : 0;
    let thr: number | undefined;
    if (x.type === 'top' || x.type === 'bottom') {
      const n = Math.max(1, x.pct ? Math.floor((nums.length * (x.rank ?? 10)) / 100) || 1 : x.rank ?? 10);
      thr = x.type === 'top' ? nums[Math.max(0, nums.length - n)] : nums[Math.min(nums.length - 1, n - 1)];
    }
    const operand = (s: string | undefined, r: number, c: number): CV => {
      const t = (s ?? '').trim();
      if (t.startsWith('=')) {
        const m = /^=\s*\$([A-Z]{1,3})\$(\d+)\s*$/i.exec(t);
        if (m && ctx.get) { const cc = m[1].toUpperCase().split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1; return ctx.get(+m[2] - 1, cc); }
        const a0 = areasOf(x)[0];
        return ctx.expr ? ctx.expr(t.slice(1), r, c, a0.r0, a0.c0) : '';
      }
      const q = /^"(.*)"$/.exec(t); if (q) return q[1];
      return cfValue(t);
    };
    const a0 = areasOf(x)[0];
    const toNum = (s: string | undefined) => { const t = (s ?? '').trim(); if (t.startsWith('=')) { const v = ctx.expr ? ctx.expr(t.slice(1), a0.r0, a0.c0, a0.r0, a0.c0) : 0; return typeof v === 'number' ? v : typeof v === 'boolean' ? +v : +v || 0; } return +t || 0; };
    const resolve = (vo: CfVo) => vo.t === 'min' ? min : vo.t === 'max' ? max : vo.t === 'percent' ? min + ((max - min) * toNum(vo.v)) / 100 : vo.t === 'percentile' ? pctile(nums, toNum(vo.v) / 100) : toNum(vo.t === 'formula' && !(vo.v ?? '').startsWith('=') ? '=' + (vo.v ?? '') : vo.v);
    const pts = (x.vo?.length ? x.vo : defaultVo(x)).map(resolve);
    return { x, nums, min, max, avg, mid: pctile(nums, 0.5), thr, counts, pts, operand };
  });
}

const today = () => { const d = new Date(); return toSerial(d.getFullYear(), d.getMonth() + 1, d.getDate()); };
function inPeriod(v: number, p: CF['period']): boolean {
  const t = today(), d = Math.floor(v), wd = fromSerial(t).getUTCDay(), w0 = t - wd;
  const mStart = (off: number) => { const x = fromSerial(t); return toSerial(x.getUTCFullYear(), x.getUTCMonth() + 1 + off, 1); };
  switch (p) {
    case 'yesterday': return d === t - 1;
    case 'today': return d === t;
    case 'tomorrow': return d === t + 1;
    case 'last7Days': return d >= t - 6 && d <= t;
    case 'lastWeek': return d >= w0 - 7 && d < w0;
    case 'thisWeek': return d >= w0 && d < w0 + 7;
    case 'nextWeek': return d >= w0 + 7 && d < w0 + 14;
    case 'lastMonth': return d >= mStart(-1) && d < mStart(0);
    case 'thisMonth': return d >= mStart(0) && d < mStart(1);
    case 'nextMonth': return d >= mStart(1) && d < mStart(2);
    default: return false;
  }
}
/** so sánh như công thức Excel: số < chữ < TRUE/FALSE */
const rank = (v: CV) => (typeof v === 'number' ? 0 : typeof v === 'boolean' ? 2 : 1);
const cmp = (a: CV, b: CV) => (rank(a) !== rank(b) ? rank(a) - rank(b) : typeof a === 'number' && typeof b === 'number' ? a - b : lc(a).localeCompare(lc(b)));
/** Ô (r, c) thỏa quy tắc dạng "tô ô" (không gồm thanh/thang/biểu tượng)? */
function matches(p: Prep, r: number, c: number, v: CV, ctx: CfCtx): boolean {
  const x = p.x;
  switch (x.type) {
    case 'gt': case 'lt': case 'ge': case 'le': case 'eq': case 'ne': case 'between': case 'notBetween': {
      if (v === '' || isErr(v)) return false;
      const a = p.operand(x.a ?? (x.v !== undefined ? String(x.v) : '0'), r, c);
      const k = cmp(v, a);
      if (x.type === 'gt') return k > 0; if (x.type === 'lt') return k < 0; if (x.type === 'ge') return k >= 0; if (x.type === 'le') return k <= 0;
      if (x.type === 'eq') return k === 0; if (x.type === 'ne') return k !== 0;
      const b = p.operand(x.b, r, c); const lo = cmp(a, b) <= 0 ? a : b, hi = lo === a ? b : a;
      const inside = cmp(v, lo) >= 0 && cmp(v, hi) <= 0;
      return x.type === 'between' ? inside : !inside;
    }
    case 'text': {
      if (isErr(v)) return false;
      const s = lc(v), t = (x.text ?? '').toLowerCase();
      return x.textOp === 'notContains' ? !s.includes(t) : x.textOp === 'begins' ? s.startsWith(t) : x.textOp === 'ends' ? s.endsWith(t) : s.includes(t);
    }
    case 'date': return typeof v === 'number' && inPeriod(v, x.period);
    case 'dup': return v !== '' && !isErr(v) && (p.counts?.get(lc(v)) ?? 0) > 1;
    case 'uniq': return v !== '' && !isErr(v) && (p.counts?.get(lc(v)) ?? 0) === 1;
    case 'top': return typeof v === 'number' && p.thr !== undefined && v >= p.thr;
    case 'bottom': return typeof v === 'number' && p.thr !== undefined && v <= p.thr;
    case 'above': return typeof v === 'number' && (x.eqAvg ? v >= p.avg : v > p.avg);
    case 'below': return typeof v === 'number' && (x.eqAvg ? v <= p.avg : v < p.avg);
    case 'blank': return v === '' || (typeof v === 'string' && !v.trim());
    case 'noBlank': return !(v === '' || (typeof v === 'string' && !v.trim()));
    case 'err': return isErr(v);
    case 'noErr': return !isErr(v);
    case 'expr': {
      if (!ctx.expr || !x.formula) return false;
      const a0 = areasOf(x)[0];
      const res = ctx.expr(x.formula.replace(/^=/, ''), r, c, a0.r0, a0.c0);
      return res === true || (typeof res === 'number' && res !== 0) || (typeof res === 'string' && res.toUpperCase() === 'TRUE');
    }
    default: return false;
  }
}

/** Định dạng có điều kiện của một ô: quy tắc đứng trước (ưu tiên cao hơn) thắng khi trùng thuộc tính; "Dừng nếu đúng" chặn các quy tắc sau */
export function cfAt(prep: Prep[], r: number, c: number, ctx: CfCtx): CfStyle | null {
  let out: CfStyle | null = null;
  let v: CV | undefined;
  for (const p of prep) {
    const x = p.x;
    if (!ruleHas(x, r, c)) continue;
    if (v === undefined) v = ctx.get(r, c);
    const o: CfStyle = (out ??= {});
    if (x.type === 'bar') {
      if (typeof v !== 'number' || o.bar) continue;
      const [lo, hi] = [p.pts[0] ?? p.min, p.pts[1] ?? p.max];
      const t = hi > lo ? Math.max(0, Math.min(1, (v - lo) / (hi - lo))) : 1;
      o.bar = { pct: 10 + 80 * t, color: x.barColor ?? BAR_COLORS[0][0], solid: !!x.barSolid };
      if (x.showValue === false) o.hideValue = true;
    } else if (x.type === 'scale') {
      if (typeof v !== 'number' || o.fill) continue;
      const cols = x.colors?.length ? x.colors : SCALES[0].colors;
      const pts = p.pts.length === cols.length ? p.pts : cols.length === 2 ? [p.min, p.max] : [p.min, p.mid, p.max];
      if (v <= pts[0]) o.fill = cols[0];
      else if (v >= pts[pts.length - 1]) o.fill = cols[cols.length - 1];
      else { let k = 0; while (k < pts.length - 2 && v > pts[k + 1]) k++; const span = pts[k + 1] - pts[k]; o.fill = mixHex(cols[k], cols[k + 1], span > 0 ? (v - pts[k]) / span : 1); }
    } else if (x.type === 'icons') {
      if (typeof v !== 'number' || o.icon) continue;
      const set = x.iconSet ?? '3Arrows', n = iconCount(set);
      const vos = x.vo?.length === n ? x.vo : defaultVo(x);
      let idx = 0; for (let k = n - 1; k >= 1; k--) { const t = p.pts[k] ?? 0; if (vos[k]?.gt ? v > t : v >= t) { idx = k; break; } }
      if (x.reverse) idx = n - 1 - idx;
      o.icon = cfIconSvg(set, idx);
      if (x.showValue === false) o.hideValue = true;
    } else {
      if (!matches(p, r, c, v, ctx)) continue;
      const f = fmtOfRule(x) ?? {};
      for (const k of ['fill', 'color', 'b', 'i', 'u', 's', 'border'] as const) if (f[k] !== undefined && o[k] === undefined) (o as Record<string, unknown>)[k] = f[k];
    }
    if (x.stop) break;
  }
  return out && Object.keys(out).length ? out : null;
}

/** CSS của kết quả (dùng cho lưới và bản in) */
export function cfCss(s: CfStyle, baseFill?: string): Record<string, string> {
  const o: Record<string, string> = {};
  const fill = s.fill ?? baseFill;
  // một thuộc tính background duy nhất (thanh dữ liệu vẽ đè lên màu nền ô như Excel)
  if (s.bar) {
    const { pct, color, solid } = s.bar;
    const grad = solid ? `linear-gradient(90deg, ${color} ${pct}%, transparent ${pct}%)` : `linear-gradient(90deg, ${color}, ${lighten(color, 0.85)} ${pct}%, transparent ${pct}%)`;
    o.background = `${grad} left center / 100% 78% no-repeat${fill ? `, ${fill}` : ''}`;
  } else if (s.fill) o.background = s.fill;
  if (s.color) o.color = s.color;
  if (s.b) o.fontWeight = '700';
  if (s.i) o.fontStyle = 'italic';
  if (s.u || s.s) o.textDecoration = [s.u ? 'underline' : '', s.s ? 'line-through' : ''].filter(Boolean).join(' ');
  if (s.border) o.boxShadow = `inset 0 0 0 1px ${s.border}`;
  return o;
}
export const cssText = (o: Record<string, string>) => Object.entries(o).map(([k, v]) => `${k.replace(/[A-Z]/g, (m) => '-' + m.toLowerCase())}:${v}`).join(';');

/* ---------- mô tả quy tắc (Quản lý quy tắc) ---------- */
export const PERIODS: [NonNullable<CF['period']>, string][] = [['yesterday', 'Hôm qua'], ['today', 'Hôm nay'], ['tomorrow', 'Ngày mai'], ['last7Days', 'Trong 7 ngày qua'], ['lastWeek', 'Tuần trước'], ['thisWeek', 'Tuần này'], ['nextWeek', 'Tuần sau'], ['lastMonth', 'Tháng trước'], ['thisMonth', 'Tháng này'], ['nextMonth', 'Tháng sau']];
export const OPS: [CF['type'], string, string][] = [['between', 'nằm giữa', 'Nằm giữa'], ['notBetween', 'không nằm giữa', 'Không nằm giữa'], ['eq', '=', 'Bằng'], ['ne', '<>', 'Khác'], ['gt', '>', 'Lớn hơn'], ['lt', '<', 'Nhỏ hơn'], ['ge', '>=', 'Lớn hơn hoặc bằng'], ['le', '<=', 'Nhỏ hơn hoặc bằng']];
export function cfDesc(x: CF): string {
  const a = x.a ?? (x.v !== undefined ? String(x.v) : '');
  switch (x.type) {
    case 'between': return `Giá trị ô nằm giữa ${a} và ${x.b ?? ''}`;
    case 'notBetween': return `Giá trị ô không nằm giữa ${a} và ${x.b ?? ''}`;
    case 'gt': case 'lt': case 'ge': case 'le': case 'eq': case 'ne': return `Giá trị ô ${OPS.find((o) => o[0] === x.type)![1]} ${a}`;
    case 'text': return `Văn bản ${x.textOp === 'notContains' ? 'không chứa' : x.textOp === 'begins' ? 'bắt đầu bằng' : x.textOp === 'ends' ? 'kết thúc bằng' : 'có chứa'} "${x.text ?? ''}"`;
    case 'date': return `Ngày xảy ra: ${PERIODS.find((p) => p[0] === x.period)?.[1] ?? ''}`;
    case 'dup': return 'Giá trị trùng lặp';
    case 'uniq': return 'Giá trị duy nhất';
    case 'top': return `${x.rank ?? 10}${x.pct ? '%' : ''} đầu`;
    case 'bottom': return `${x.rank ?? 10}${x.pct ? '%' : ''} cuối`;
    case 'above': return x.eqAvg ? 'Lớn hơn hoặc bằng trung bình' : 'Trên trung bình';
    case 'below': return x.eqAvg ? 'Nhỏ hơn hoặc bằng trung bình' : 'Dưới trung bình';
    case 'blank': return 'Ô trống';
    case 'noBlank': return 'Ô không trống';
    case 'err': return 'Ô có lỗi';
    case 'noErr': return 'Ô không có lỗi';
    case 'expr': return `Công thức: =${(x.formula ?? '').replace(/^=/, '')}`;
    case 'bar': return 'Thanh dữ liệu';
    case 'scale': return `Thang ${(x.colors?.length ?? 3)} màu`;
    case 'icons': return `Bộ biểu tượng: ${ICON_SETS.flatMap((g) => g.sets).find((s) => s.id === (x.iconSet ?? '3Arrows'))?.name ?? x.iconSet}`;
    default: return 'Quy tắc';
  }
}

/* ---------- vùng áp dụng (ô "Áp dụng cho" của Quản lý quy tắc) ---------- */
const MAXR = 1048575, MAXC = 16383;
/** vùng → chữ kiểu Excel "=$A$1:$B$5,$D:$D" */
export function sqrefText(x: CF): string {
  return '=' + areasOf(x).map((a) => {
    if (a.r0 === 0 && a.r1 >= MAXR) return `$${colName(a.c0)}:$${colName(a.c1)}`;
    if (a.c0 === 0 && a.c1 >= MAXC) return `$${a.r0 + 1}:$${a.r1 + 1}`;
    const one = (r: number, c: number) => `$${colName(c)}$${r + 1}`;
    return a.r0 === a.r1 && a.c0 === a.c1 ? one(a.r0, a.c0) : `${one(a.r0, a.c0)}:${one(a.r1, a.c1)}`;
  }).join(',');
}
/** chữ "=$A$1:$B$5,$D:$D" (dấu phẩy, chấm phẩy hoặc dấu cách) → các vùng; sai cú pháp → null */
export function parseSqref(s: string): Rect[] | null {
  const parts = s.replace(/^=/, '').replace(/\$/g, '').split(/[,;\s]+/).filter(Boolean);
  if (!parts.length) return null;
  const out: Rect[] = [];
  for (const p0 of parts) {
    const p = p0.toUpperCase();
    let m = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(p);
    if (m) { const a = parseAddr(m[1] + '1')![1], b = parseAddr(m[2] + '1')![1]; out.push({ r0: 0, r1: MAXR, c0: Math.min(a, b), c1: Math.max(a, b) }); continue; }
    m = /^(\d+):(\d+)$/.exec(p);
    if (m && +m[1] > 0 && +m[2] > 0) { out.push({ r0: Math.min(+m[1], +m[2]) - 1, r1: Math.max(+m[1], +m[2]) - 1, c0: 0, c1: MAXC }); continue; }
    const seg = p.split(':');
    if (seg.length > 2) return null;
    const pa = parseAddr(seg[0]), pb = seg[1] ? parseAddr(seg[1]) : pa;
    if (!pa || !pb) return null;
    out.push({ r0: Math.min(pa[0], pb[0]), c0: Math.min(pa[1], pb[1]), r1: Math.max(pa[0], pb[0]), c1: Math.max(pa[1], pb[1]) });
  }
  return out;
}
/** đặt lại vùng áp dụng của quy tắc */
export function withAreas(x: CF, areas: Rect[]): CF {
  const { r0, c0, r1, c1 } = areas[0];
  const y: CF = { ...x, r0, c0, r1, c1 };
  if (areas.length > 1) y.more = areas.slice(1); else delete y.more;
  return y;
}

/** vùng a trừ vùng s → tối đa 4 vùng còn lại */
function subtract(a: Rect, s: Rect): Rect[] {
  if (s.r0 > a.r1 || s.r1 < a.r0 || s.c0 > a.c1 || s.c1 < a.c0) return [a];
  const out: Rect[] = [];
  if (a.r0 < s.r0) out.push({ r0: a.r0, r1: s.r0 - 1, c0: a.c0, c1: a.c1 });
  if (a.r1 > s.r1) out.push({ r0: s.r1 + 1, r1: a.r1, c0: a.c0, c1: a.c1 });
  const r0 = Math.max(a.r0, s.r0), r1 = Math.min(a.r1, s.r1);
  if (a.c0 < s.c0) out.push({ r0, r1, c0: a.c0, c1: s.c0 - 1 });
  if (a.c1 > s.c1) out.push({ r0, r1, c0: s.c1 + 1, c1: a.c1 });
  return out;
}
/** "Xóa quy tắc khỏi ô đã chọn" như Excel: bỏ vùng chọn khỏi vùng áp dụng của từng quy tắc; quy tắc không còn ô nào thì bị xóa */
export function cfClearRect(rules: CF[], s: Rect): CF[] {
  const out: CF[] = [];
  for (const x of rules) {
    if (!ruleTouches(x, s)) { out.push(x); continue; }
    const left = areasOf(x).flatMap((a) => subtract(a, s));
    if (left.length) out.push(withAreas(x, left));
  }
  return out;
}

/* ---------- sao chép / dán / chép định dạng mang theo quy tắc (như Excel) ---------- */
const inter = (a: Rect, b: Rect): Rect | null => {
  const r = { r0: Math.max(a.r0, b.r0), r1: Math.min(a.r1, b.r1), c0: Math.max(a.c0, b.c0), c1: Math.min(a.c1, b.c1) };
  return r.r0 <= r.r1 && r.c0 <= r.c1 ? r : null;
};
const shiftF = (f: string, dr: number, dc: number) => shiftFormula('=' + f.replace(/^=/, ''), dr, dc).slice(1);
/** đổi ô gốc của quy tắc (công thức/toán hạng viết cho ô trên trái) đi (dr, dc): tham chiếu tương đối dời theo */
function reanchor(x: CF, dr: number, dc: number): CF {
  if (!dr && !dc) return x;
  const y: CF = { ...x };
  if (y.formula) y.formula = shiftF(y.formula, dr, dc);
  if (y.a?.startsWith('=')) y.a = '=' + shiftF(y.a, dr, dc);
  if (y.b?.startsWith('=')) y.b = '=' + shiftF(y.b, dr, dc);
  if (y.vo) y.vo = y.vo.map((v) => (v.v?.startsWith('=') ? { ...v, v: '=' + shiftF(v.v, dr, dc) } : v));
  return y;
}
/** các quy tắc phủ vùng nguồn, cắt theo vùng nguồn (để dán sang chỗ khác) */
export function cfSlice(rules: CF[] | undefined, src: Rect): CF[] {
  const out: CF[] = [];
  for (const x of rules ?? []) {
    const areas = areasOf(x).map((a) => inter(a, src)).filter((a): a is Rect => !!a);
    if (!areas.length) continue;
    const y = reanchor(withAreas(x, areas), areas[0].r0 - x.r0, areas[0].c0 - x.c0);
    delete y.x14id;
    out.push(y);
  }
  return out;
}
/** dán quy tắc đã cắt từ vùng nguồn lên vùng đích (lặp theo khuôn nếu vùng đích lớn hơn); quy tắc cũ ở vùng đích bị thay như Excel */
export function cfPaste(rules: CF[] | undefined, slice: CF[], src: Rect, tgt: Rect): CF[] {
  const H = src.r1 - src.r0 + 1, W = src.c1 - src.c0 + 1;
  const base = cfClearRect(rules ?? [], tgt);
  const add: CF[] = [];
  for (const x of slice) {
    const areas: Rect[] = [];
    for (let tr = tgt.r0; tr <= tgt.r1; tr += H) for (let tc = tgt.c0; tc <= tgt.c1; tc += W) {
      const dr = tr - src.r0, dc = tc - src.c0;
      for (const a of areasOf(x)) { const b = inter({ r0: a.r0 + dr, r1: a.r1 + dr, c0: a.c0 + dc, c1: a.c1 + dc }, tgt); if (b) areas.push(b); }
    }
    if (!areas.length) continue;
    // ô gốc mới = ô trên trái của vùng đầu; công thức viết cho ô gốc cũ dời theo (như dán công thức)
    add.push(reanchor(withAreas(x, areas), areas[0].r0 - x.r0, areas[0].c0 - x.c0));
  }
  return [...add, ...base];
}
