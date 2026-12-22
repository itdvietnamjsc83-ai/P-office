import { useState } from 'react';
import { ChartColumn, ChartColumnStacked, ChartBar, ChartLine, ChartArea, ChartPie, CircleDashed, ChartScatter, Plus, Minus } from 'lucide-react';
import { Dialog } from '../../shell/ui';

/* Biểu đồ chèn vào văn bản: dữ liệu lưu trong data-chart, hình vẽ là SVG tĩnh để in đúng như trên màn hình.
   Màu loại (categorical) theo thứ tự cố định, đã kiểm tra phân biệt được với người mù màu (8 màu). */
export type ChartType = 'col' | 'colStack' | 'bar' | 'line' | 'area' | 'pie' | 'donut' | 'scatter';
export type ChartSpec = {
  type: ChartType;
  title: string;
  cats: string[];
  series: { name: string; values: number[] }[];
  legend: 'bottom' | 'right' | 'top' | 'none';
  labels: boolean;
  grid: boolean;
  palette: 'default' | 'theme' | 'mono';
  w: number;
  h: number;
  /** định dạng đọc từ tệp Office (màu chuỗi/điểm, cột chồng ngang, trục ẩn, lỗ vành khuyên, nền trong suốt, cỡ chữ, nhãn) */
  fx?: ChartFx;
};
export type ChartFx = {
  colors?: (string | null)[];
  ptColors?: (string | null)[];
  /** đường không vẽ dấu điểm (c:marker symbol none) */ noMarker?: boolean;
  /** tiêu đề trục giá trị (xoay dọc bên trái) */ yTitle?: string;
  /** viền vùng biểu đồ của tệp Office: bo góc (c:roundedCorners vắng/1) hay vuông */ frame?: 'round' | 'square';
  stack?: boolean;
  gap?: number;
  noValAx?: boolean;
  hole?: number;
  noTotal?: boolean;
  bg?: string;
  fs?: number;
  ink?: string;
  lblColor?: string;
  lblHideZero?: boolean;
  lblCtr?: boolean;
};

export const CHART_TYPES: { id: ChartType; label: string; icon: typeof ChartColumn }[] = [
  { id: 'col', label: 'Cột', icon: ChartColumn },
  { id: 'colStack', label: 'Cột chồng', icon: ChartColumnStacked },
  { id: 'bar', label: 'Thanh ngang', icon: ChartBar },
  { id: 'line', label: 'Đường', icon: ChartLine },
  { id: 'area', label: 'Vùng', icon: ChartArea },
  { id: 'pie', label: 'Tròn', icon: ChartPie },
  { id: 'donut', label: 'Vành khuyên', icon: CircleDashed },
  { id: 'scatter', label: 'Phân tán (XY)', icon: ChartScatter },
];

const SERIES = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
const MONO = ['#1e3a5f', '#2f5f8f', '#4a83b8', '#79a8d6', '#a9c9ea', '#d3e4f5'];
const INK = '#1e293b', INK2 = '#64748b', GRID = '#e2e8f0', SURF = '#ffffff';

export const DEFAULT_CHART: ChartSpec = {
  type: 'col',
  title: 'Kinh phí theo giai đoạn (triệu đồng)',
  cats: ['Quý 1', 'Quý 2', 'Quý 3', 'Quý 4'],
  series: [
    { name: 'Writer', values: [420, 560, 610, 380] },
    { name: 'Sheet', values: [300, 480, 520, 410] },
    { name: 'Slide', values: [180, 260, 340, 290] },
  ],
  legend: 'bottom',
  labels: false,
  grid: true,
  palette: 'default',
  w: 560,
  h: 320,
};

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const fmt = (n: number) => (Math.abs(n) >= 1000 ? n.toLocaleString('vi-VN') : String(Math.round(n * 100) / 100).replace('.', ','));

/** Trục giá trị tự động như Excel/PowerPoint: bước chính 1–2–5×10ⁿ (khoảng 1/6 biên độ), đầu trục = bội của bước vượt
 *  giá trị lớn nhất thêm 5% biên độ (258 → 0–300 bước 50; 2.076 → 0–2.500 bước 500) */
export function axisScale(minV: number, maxV: number): { min: number; max: number; unit: number } {
  if (!(maxV > minV)) maxV = minV + 1;
  const span = maxV - Math.min(0, minV);
  const raw = span / 6, p = Math.pow(10, Math.floor(Math.log10(raw))), m = raw / p;
  const unit = (m <= 1 ? 1 : m <= 2 ? 2 : m <= 5 ? 5 : 10) * p;
  const max = maxV > 0 ? Math.ceil((maxV + span * 0.05) / unit - 1e-9) * unit : 0;
  const min = minV < 0 ? Math.floor((minV - span * 0.05) / unit + 1e-9) * unit : 0;
  return { min, max: max > min ? max : min + unit, unit };
}

export function colorsFor(spec: ChartSpec, theme: string[]) {
  if (spec.palette === 'theme') return theme.concat(SERIES);
  if (spec.palette === 'mono') return MONO;
  return SERIES;
}

/** Vẽ biểu đồ ra chuỗi SVG. */
export function chartSvg(spec: ChartSpec, theme: string[] = []): string {
  const { w, h } = spec;
  const fx = spec.fx ?? {};
  const base = colorsFor(spec, theme);
  const pie0 = spec.type === 'pie' || spec.type === 'donut';
  const own = pie0 ? fx.ptColors : fx.colors;
  const col = own?.length ? base.map((c, i) => own[i] ?? c).concat(own.slice(base.length).map((c, i) => c ?? base[i % base.length])) : base;
  const FS = fx.fs ?? 11.5, INKc = fx.ink ?? INK;
  const pie = spec.type === 'pie' || spec.type === 'donut';
  // một chuỗi tô mỗi điểm một màu (c:varyColors của tệp): chú giải liệt kê danh mục như Office
  const byPt = !pie && spec.series.length === 1 && !!fx.ptColors?.length;
  const ptCol = (i: number) => (byPt ? fx.ptColors![i] ?? base[i % base.length] : col[0]);
  const names = pie || byPt ? spec.cats : spec.series.map((s) => s.name);
  const legCol = (i: number) => (byPt ? ptCol(i) : col[i % col.length]);
  const showLegend = spec.legend !== 'none' && names.length >= 2;
  const titleH = spec.title ? 30 : 8;
  const legH = showLegend && (spec.legend === 'bottom' || spec.legend === 'top') ? 26 : 0;
  const legW = showLegend && spec.legend === 'right' ? 120 : 0;
  const out: string[] = [];
  out.push(`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="Arial, sans-serif" role="img" aria-label="${esc(spec.title || 'Biểu đồ')}">`);
  if (fx.bg !== 'none') out.push(`<rect width="${w}" height="${h}" fill="${fx.bg ?? SURF}"/>`);
  if (fx.frame) out.push(`<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="${fx.frame === 'round' ? 8 : 0}" fill="none" stroke="#D9D9D9"/>`);
  if (spec.title) out.push(`<text x="${w / 2}" y="20" text-anchor="middle" font-size="14" font-weight="700" fill="${INK}">${esc(spec.title)}</text>`);
  // legend
  if (showLegend) {
    if (legW) {
      names.forEach((n, i) => {
        const y = titleH + 14 + i * 20;
        out.push(`<rect x="${w - legW + 6}" y="${y - 9}" width="10" height="10" rx="2" fill="${legCol(i)}"/><text x="${w - legW + 22}" y="${y}" font-size="${FS}" fill="${INKc}">${esc(n)}</text>`);
      });
    } else {
      const widths = names.map((n) => 22 + n.length * FS * 0.57 + 12);
      const total = widths.reduce((a, b) => a + b, 0);
      let x = Math.max(6, (w - total) / 2);
      const y = spec.legend === 'top' ? titleH + 12 : h - 9;
      names.forEach((n, i) => {
        out.push(`<rect x="${x}" y="${y - 9}" width="10" height="10" rx="2" fill="${legCol(i)}"/><text x="${x + 15}" y="${y}" font-size="${FS}" fill="${INKc}">${esc(n)}</text>`);
        x += widths[i];
      });
    }
  }
  const top = titleH + (spec.legend === 'top' ? legH : 0) + 8;
  const bottom = h - (spec.legend === 'bottom' ? legH : 0) - 8;
  const left = 8 + (fx.yTitle ? 18 : 0), right = w - legW - 10;

  if (pie) {
    const vals = spec.series[0]?.values ?? [];
    const sum = vals.reduce((a, b) => a + Math.max(0, b || 0), 0) || 1;
    const cx = (left + right) / 2, cy = (top + bottom) / 2, r = Math.max(10, Math.min(right - left, bottom - top) / 2 - 6);
    const r0 = spec.type === 'donut' ? r * (fx.hole != null ? fx.hole / 100 : 0.58) : 0;
    let a = -Math.PI / 2;
    vals.forEach((v, i) => {
      const f = Math.max(0, v || 0) / sum;
      if (!f) return;
      const a2 = a + f * Math.PI * 2;
      const large = a2 - a > Math.PI ? 1 : 0;
      const p = (rr: number, ang: number) => `${(cx + rr * Math.cos(ang)).toFixed(2)} ${(cy + rr * Math.sin(ang)).toFixed(2)}`;
      const d = f >= 0.9999
        ? `M${p(r, 0)} A${r} ${r} 0 1 1 ${p(r, Math.PI)} A${r} ${r} 0 1 1 ${p(r, 0)}` + (r0 ? ` M${p(r0, 0)} A${r0} ${r0} 0 1 0 ${p(r0, Math.PI)} A${r0} ${r0} 0 1 0 ${p(r0, 0)}` : '')
        : r0
          ? `M${p(r, a)} A${r} ${r} 0 ${large} 1 ${p(r, a2)} L${p(r0, a2)} A${r0} ${r0} 0 ${large} 0 ${p(r0, a)} Z`
          : `M${cx} ${cy} L${p(r, a)} A${r} ${r} 0 ${large} 1 ${p(r, a2)} Z`;
      out.push(`<path d="${d}" fill="${col[i % col.length]}" stroke="${SURF}" stroke-width="2" fill-rule="evenodd"><title>${esc(spec.cats[i] ?? '')}: ${fmt(v)} (${Math.round(f * 100)}%)</title></path>`);
      if (spec.labels && f > 0.04) {
        const mid = (a + a2) / 2, lr = r0 ? (r + r0) / 2 : r * 0.64;
        out.push(`<text x="${cx + lr * Math.cos(mid)}" y="${cy + lr * Math.sin(mid) + 4}" text-anchor="middle" font-size="11" font-weight="700" fill="#fff">${Math.round(f * 100)}%</text>`);
      }
      a = a2;
    });
    if (r0 && !fx.noTotal) out.push(`<text x="${cx}" y="${cy + 5}" text-anchor="middle" font-size="15" font-weight="700" fill="${INK}">${fmt(sum)}</text>`);
    out.push('</svg>');
    return out.join('');
  }

  const S = spec.series, C = spec.cats;
  const horiz = spec.type === 'bar';
  const stacked = spec.type === 'colStack' || (horiz && !!fx.stack);
  const scatter = spec.type === 'scatter';
  let maxV = 0, minV = 0;
  if (stacked) C.forEach((_, i) => { maxV = Math.max(maxV, S.reduce((a, s) => a + Math.max(0, s.values[i] || 0), 0)); });
  else S.forEach((s) => s.values.forEach((v) => { maxV = Math.max(maxV, v || 0); minV = Math.min(minV, v || 0); }));
  const ax = axisScale(minV, maxV), vmax = ax.max, vmin = ax.min;
  const ticks = Math.max(1, Math.round((vmax - vmin) / ax.unit));
  const cfs = fx.fs ?? 11, vfs = fx.fs ?? 10.5, lfs = fx.fs ? fx.fs * 0.95 : 10;
  const valAx = !fx.noValAx;
  const labW = horiz ? Math.min(w * 0.4, 10 + Math.max(...C.map((c) => c.length)) * cfs * 0.56) : valAx ? Math.max(34, 8 + fmt(vmax).length * 6.6) : 6;
  const px0 = left + labW, px1 = right, py0 = top + 4, py1 = bottom - (horiz && !valAx ? 4 : 20);
  if (fx.yTitle) out.push(`<text transform="rotate(-90 14 ${(py0 + py1) / 2})" x="14" y="${(py0 + py1) / 2 + 4}" text-anchor="middle" font-size="${FS}" font-weight="700" fill="${INKc}">${esc(fx.yTitle)}</text>`);
  const scaleV = (v: number) => (horiz ? px0 + ((v - vmin) / (vmax - vmin)) * (px1 - px0) : py1 - ((v - vmin) / (vmax - vmin)) * (py1 - py0));
  // grid + value axis labels
  for (let t = 0; t <= ticks; t++) {
    const v = vmin + ((vmax - vmin) * t) / ticks;
    const p = scaleV(v);
    if (horiz) {
      if (spec.grid || (t === 0 && valAx)) out.push(`<line x1="${p}" y1="${py0}" x2="${p}" y2="${py1}" stroke="${t === 0 ? INK2 : GRID}" stroke-width="1"/>`);
      if (valAx) out.push(`<text x="${p}" y="${py1 + 14}" text-anchor="middle" font-size="${vfs}" fill="${INK2}">${fmt(v)}</text>`);
    } else {
      if (spec.grid || (v === 0 && valAx)) out.push(`<line x1="${px0}" y1="${p}" x2="${px1}" y2="${p}" stroke="${v === 0 ? INK2 : GRID}" stroke-width="1"/>`);
      if (valAx) out.push(`<text x="${px0 - 6}" y="${p + 4}" text-anchor="end" font-size="${vfs}" fill="${INK2}">${fmt(v)}</text>`);
    }
  }
  const n = Math.max(1, C.length);
  const band = ((horiz ? py1 - py0 : px1 - px0) / n);
  // thanh ngang: danh mục đầu tiên ở dưới cùng
  const slot = (i: number) => (horiz ? py0 + band * (n - 1 - i) : px0 + band * i);
  C.forEach((c, i) => {
    const mid = slot(i) + band / 2;
    if (horiz) out.push(`<text x="${px0 - 6}" y="${mid + cfs * 0.36}" text-anchor="end" font-size="${cfs}" fill="${INKc}">${esc(c)}</text>`);
    else out.push(`<text x="${mid}" y="${py1 + 14}" text-anchor="middle" font-size="${cfs}" fill="${INKc}">${esc(c)}</text>`);
  });
  const z = scaleV(0);
  const lbl = (v: number) => (fx.lblHideZero && !(v > 0) ? '' : fmt(v));
  const gapF = fx.gap != null ? 1 / (1 + fx.gap / 100) : undefined;
  if ((spec.type === 'col' || spec.type === 'bar') && !stacked) {
    // Excel: gapWidth = khe giữa hai nhóm tính theo % bề rộng MỘT cột, các cột trong nhóm sát nhau (overlap 0)
    const k = Math.max(1, S.length), file = fx.gap != null;
    const groupW = file ? (band * k) / (k + fx.gap! / 100) : band * 0.72, gapIn = file ? 0 : 2;
    const bw = Math.max(2, groupW / k - gapIn);
    S.forEach((s, si) => C.forEach((c, i) => {
      const v = s.values[i] || 0;
      const start = slot(i) + (band - groupW) / 2 + si * (bw + gapIn);
      const p = scaleV(v);
      const len = Math.abs(p - z), r = file ? 0 : Math.min(4, bw / 2, len);
      const fill = byPt ? ptCol(i) : col[si % col.length];
      const tip = `<title>${esc(s.name)} · ${esc(c)}: ${fmt(v)}</title>`;
      let d: string;
      const lc = fx.lblColor ?? INKc;
      if (horiz) {
        const x0 = Math.min(p, z), x1 = Math.max(p, z), y0 = start, y1 = start + bw;
        d = v >= 0 ? `M${x0} ${y0} H${x1 - r} Q${x1} ${y0} ${x1} ${y0 + r} V${y1 - r} Q${x1} ${y1} ${x1 - r} ${y1} H${x0} Z` : `M${x1} ${y0} H${x0 + r} Q${x0} ${y0} ${x0} ${y0 + r} V${y1 - r} Q${x0} ${y1} ${x0 + r} ${y1} H${x1} Z`;
        if (spec.labels && lbl(v)) out.push(fx.lblCtr ? `<text x="${(x0 + x1) / 2}" y="${y0 + bw / 2 + lfs * 0.36}" text-anchor="middle" font-size="${lfs}" fill="${lc}">${lbl(v)}</text>` : `<text x="${(v >= 0 ? x1 + 4 : x0 - 4)}" y="${y0 + bw / 2 + 4}" text-anchor="${v >= 0 ? 'start' : 'end'}" font-size="${lfs}" fill="${lc}">${lbl(v)}</text>`);
      } else {
        const x0 = start, x1 = start + bw, yt = Math.min(p, z), yb = Math.max(p, z);
        d = v >= 0 ? `M${x0} ${yb} V${yt + r} Q${x0} ${yt} ${x0 + r} ${yt} H${x1 - r} Q${x1} ${yt} ${x1} ${yt + r} V${yb} Z` : `M${x0} ${yt} V${yb - r} Q${x0} ${yb} ${x0 + r} ${yb} H${x1 - r} Q${x1} ${yb} ${x1} ${yb - r} V${yt} Z`;
        if (spec.labels && lbl(v)) out.push(`<text x="${x0 + bw / 2}" y="${fx.lblCtr ? (yt + yb) / 2 + lfs * 0.36 : v >= 0 ? yt - 4 : yb + 12}" text-anchor="middle" font-size="${lfs}" fill="${lc}">${lbl(v)}</text>`);
      }
      out.push(`<path d="${d}" fill="${fill}">${tip}</path>`);
    }));
  } else if (stacked) {
    const bw = band * (gapF ?? 0.56);
    const file = !!spec.fx;
    C.forEach((c, i) => {
      let acc = 0;
      const s0 = slot(i) + (band - bw) / 2;
      const segs = S.map((s, si) => ({ v: Math.max(0, s.values[i] || 0), si, name: s.name })).filter((x) => x.v > 0);
      segs.forEach((g, k) => {
        const last = k === segs.length - 1, gap = k > 0 && !file ? 2 : 0; // khe 2px giữa các đoạn (biểu đồ tự tạo)
        const fill = col[g.si % col.length];
        const tip = `<title>${esc(g.name)} · ${esc(c)}: ${fmt(g.v)}</title>`;
        let d: string, lx: number, ly: number, room: number;
        if (horiz) {
          const xa = scaleV(acc) + gap, xb = scaleV(acc + g.v), r = last && !file ? Math.min(4, bw / 2, xb - xa) : 0;
          d = `M${xa} ${s0} H${xb - r} Q${xb} ${s0} ${xb} ${s0 + r} V${s0 + bw - r} Q${xb} ${s0 + bw} ${xb - r} ${s0 + bw} H${xa} Z`;
          lx = (xa + xb) / 2; ly = s0 + bw / 2 + lfs * 0.36; room = xb - xa;
        } else {
          const yb = scaleV(acc) - gap, yt = scaleV(acc + g.v), r = last && !file ? Math.min(4, bw / 2, yb - yt) : 0;
          d = `M${s0} ${yb} V${yt + r} Q${s0} ${yt} ${s0 + r} ${yt} H${s0 + bw - r} Q${s0 + bw} ${yt} ${s0 + bw} ${yt + r} V${yb} Z`;
          lx = s0 + bw / 2; ly = (yb + yt) / 2 + 4; room = yb - yt;
        }
        out.push(`<path d="${d}" fill="${fill}">${tip}</path>`);
        if (spec.labels && lbl(g.v) && room > (horiz ? lfs : 14)) out.push(`<text x="${lx}" y="${ly}" text-anchor="middle" font-size="${lfs}" font-weight="${file ? 400 : 700}" fill="${fx.lblColor ?? '#fff'}">${lbl(g.v)}</text>`);
        acc += g.v;
      });
      if (spec.labels && !file) out.push(horiz ? `<text x="${scaleV(acc) + 4}" y="${s0 + bw / 2 + 4}" font-size="10" fill="${INK}">${fmt(acc)}</text>` : `<text x="${s0 + bw / 2}" y="${scaleV(acc) - 4}" text-anchor="middle" font-size="10" fill="${INK}">${fmt(acc)}</text>`);
    });
  } else {
    // đường, vùng, phân tán
    S.forEach((s, si) => {
      const c = col[si % col.length];
      const pts = C.map((_, i) => [px0 + band * (i + 0.5), scaleV(s.values[i] || 0)] as const);
      if (spec.type === 'area') {
        out.push(`<path d="M${pts[0][0]} ${z} ${pts.map((p) => `L${p[0]} ${p[1]}`).join(' ')} L${pts[pts.length - 1][0]} ${z} Z" fill="${c}" fill-opacity="0.22"/>`);
      }
      // mỗi điểm một màu: đoạn đường kết thúc ở điểm nào mang màu điểm đó (như Office)
      if (!scatter && byPt) pts.slice(1).forEach((p, i) => out.push(`<line x1="${pts[i][0]}" y1="${pts[i][1]}" x2="${p[0]}" y2="${p[1]}" stroke="${ptCol(i + 1)}" stroke-width="2" stroke-linecap="round"/>`));
      else if (!scatter) out.push(`<polyline points="${pts.map((p) => p.join(',')).join(' ')}" fill="none" stroke="${c}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`);
      pts.forEach((p, i) => {
        if (fx.noMarker) return;
        out.push(`<circle cx="${p[0]}" cy="${p[1]}" r="${scatter ? 5 : 4}" fill="${byPt ? ptCol(i) : c}" stroke="${SURF}" stroke-width="2"><title>${esc(s.name)} · ${esc(C[i])}: ${fmt(s.values[i] || 0)}</title></circle>`);
        if (spec.labels && (i === pts.length - 1 || scatter)) out.push(`<text x="${p[0]}" y="${p[1] - 9}" text-anchor="middle" font-size="10" fill="${INK}">${fmt(s.values[i] || 0)}</text>`);
      });
    });
  }
  out.push('</svg>');
  return out.join('');
}

export const encodeSpec = (s: ChartSpec) => btoa(unescape(encodeURIComponent(JSON.stringify(s))));
export const decodeSpec = (s: string): ChartSpec | null => { try { return JSON.parse(decodeURIComponent(escape(atob(s)))); } catch { return null; } };
export const chartHtml = (s: ChartSpec, theme: string[]) => `<span class="chart" contenteditable="false" data-chart="${encodeSpec(s)}" title="Bấm đúp để sửa biểu đồ">${chartSvg(s, theme)}</span>`;

/** Hộp thoại Chèn/Sửa biểu đồ: chọn loại, sửa bảng dữ liệu, tùy chọn hiển thị, xem trước trực tiếp. */
export function ChartDialog(p: { init?: ChartSpec; edit?: boolean; theme: string[]; onClose: () => void; onDone: (s: ChartSpec) => void }) {
  const editing = p.edit ?? !!p.init;
  const [s, setS] = useState<ChartSpec>(() => JSON.parse(JSON.stringify(p.init ?? DEFAULT_CHART)));
  const up = (f: (x: ChartSpec) => void) => setS((o) => { const n: ChartSpec = JSON.parse(JSON.stringify(o)); f(n); return n; });
  const pie = s.type === 'pie' || s.type === 'donut';
  const shownSeries = pie ? s.series.slice(0, 1) : s.series;
  return (
    <Dialog title={editing ? 'Sửa biểu đồ' : 'Chèn biểu đồ'} onClose={p.onClose} width={940}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onDone(s)}>{editing ? 'Cập nhật' : 'Chèn'}</button></>}>
      <div className="ch-dlg">
        <div className="ch-types">
          {CHART_TYPES.map((t) => (
            <button key={t.id} className={s.type === t.id ? 'on' : ''} onClick={() => up((x) => { x.type = t.id; })}><t.icon size={18} /> {t.label}</button>
          ))}
        </div>
        <div className="ch-main">
          <div className="ch-prev" dangerouslySetInnerHTML={{ __html: chartSvg({ ...s, w: 520, h: 290 }, p.theme) }} />
          <div className="ch-opts">
            <label className="field">Tiêu đề<input value={s.title} onChange={(e) => up((x) => { x.title = e.target.value; })} /></label>
            <label className="field">Chú giải<select value={s.legend} onChange={(e) => up((x) => { x.legend = e.target.value as ChartSpec['legend']; })}><option value="bottom">Dưới</option><option value="top">Trên</option><option value="right">Phải</option><option value="none">Không</option></select></label>
            <label className="field">Màu<select value={s.palette} onChange={(e) => up((x) => { x.palette = e.target.value as ChartSpec['palette']; })}><option value="default">Mặc định (phân biệt rõ)</option><option value="theme">Theo màu chủ đề</option><option value="mono">Một màu (xanh đậm → nhạt)</option></select></label>
            <label className="field">Cỡ<select value={`${s.w}x${s.h}`} onChange={(e) => up((x) => { const [a, b] = e.target.value.split('x').map(Number); x.w = a; x.h = b; })}><option value="420x260">Nhỏ</option><option value="560x320">Vừa</option><option value="640x380">Lớn (rộng lề)</option></select></label>
            <label className="check"><input type="checkbox" checked={s.labels} onChange={(e) => up((x) => { x.labels = e.target.checked; })} /> Nhãn dữ liệu</label>
            <label className="check"><input type="checkbox" checked={s.grid} onChange={(e) => up((x) => { x.grid = e.target.checked; })} /> Đường lưới</label>
          </div>
        </div>
        <div className="ch-data">
          <div className="ch-data-h"><b>Dữ liệu</b>{pie && <span className="muted small"> · biểu đồ tròn dùng chuỗi đầu tiên</span>}
            <span className="sp" />
            <button className="btn" onClick={() => up((x) => { x.cats.push('Mục ' + (x.cats.length + 1)); x.series.forEach((r) => r.values.push(0)); })}><Plus size={13} /> Hàng</button>
            <button className="btn" disabled={s.cats.length <= 1} onClick={() => up((x) => { x.cats.pop(); x.series.forEach((r) => r.values.pop()); })}><Minus size={13} /> Hàng</button>
            {!pie && <button className="btn" disabled={s.series.length >= 8} onClick={() => up((x) => { x.series.push({ name: 'Chuỗi ' + (x.series.length + 1), values: x.cats.map(() => 0) }); })}><Plus size={13} /> Chuỗi</button>}
            {!pie && <button className="btn" disabled={s.series.length <= 1} onClick={() => up((x) => { x.series.pop(); })}><Minus size={13} /> Chuỗi</button>}
          </div>
          <div className="ch-grid-wrap">
            <table className="ch-grid">
              <thead><tr><th />{shownSeries.map((r, si) => <th key={si}><input value={r.name} onChange={(e) => up((x) => { x.series[si].name = e.target.value; })} /></th>)}</tr></thead>
              <tbody>
                {s.cats.map((c, i) => (
                  <tr key={i}>
                    <th><input value={c} onChange={(e) => up((x) => { x.cats[i] = e.target.value; })} /></th>
                    {shownSeries.map((r, si) => <td key={si}><input inputMode="decimal" value={String(r.values[i] ?? 0)} onChange={(e) => up((x) => { x.series[si].values[i] = Number(e.target.value.replace(/\./g, '').replace(',', '.')) || 0; })} /></td>)}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <p className="muted small">Mẹo: dán dữ liệu từ P.Office Sheet sẽ có ở bản sau; bấm đúp vào biểu đồ trong văn bản để sửa lại.</p>
        </div>
      </div>
    </Dialog>
  );
}
