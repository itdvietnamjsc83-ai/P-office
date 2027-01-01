import { formatNumber } from '../numfmt';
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
  /** gaps: chỉ số các điểm mà ô nguồn để trống: đường bị ngắt ở đó, không coi là 0 */
  series: { name: string; values: number[]; gaps?: number[] }[];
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
  /** tên trục giá trị */ yTitle?: string;
  /** tên trục danh mục (trục X) */ xTitle?: string;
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
  /** tiêu đề theo tệp: cỡ (px), đậm, màu, phông */ tt?: ChartText;
  /** vùng vẽ đặt tay (c:manualLayout layoutTarget inner): x, y, rộng, cao theo tỉ lệ khung */ plot?: number[];
  /** biểu đồ tròn khối 3 chiều: góc nghiêng (độ) */ tilt?: number;
  /** nhãn dữ liệu của biểu đồ tròn theo tệp */ lbl?: PieLabel;
};
export type ChartText = { fs?: number; b?: boolean; ink?: string; font?: string };
/** Nhãn lát: gồm tên danh mục/giá trị/phần trăm; out = đặt ngoài; off = độ dời của từng nhãn (tỉ lệ khung); box = ô nền, viền; call = có đuôi chỉ vào lát */
export type PieLabel = ChartText & { cat?: boolean; val?: boolean; pct?: boolean; sep?: string; fmt?: string; out?: boolean; off?: (number[] | null)[]; bg?: string; line?: string; call?: boolean };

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

const fontAttr = (f?: string) => (f ? ` font-family="${esc(f)}, Arial, sans-serif"` : '');
const shade = (c: string, k: number) => '#' + [1, 3, 5].map((i) => Math.round(parseInt(c.slice(i, i + 2), 16) * k).toString(16).padStart(2, '0')).join('');
/** Bề rộng chữ ước theo phông (đủ để chia dòng nhãn); không có canvas (kiểm thử đơn vị) → theo số ký tự */
let mctx: CanvasRenderingContext2D | null | undefined;
function textW(t: string, fs: number, font = 'Arial', b = false) {
  if (mctx === undefined) mctx = typeof document === 'undefined' || typeof CanvasRenderingContext2D === 'undefined' ? null : document.createElement('canvas').getContext('2d');
  if (!mctx) return t.length * fs * 0.5;
  mctx.font = `${b ? '700 ' : ''}${fs}px "${font}", Arial, sans-serif`;
  return mctx.measureText(t).width;
}

/** Biểu đồ tròn/vành khuyên theo tệp Office: khối 3 chiều nhìn phối cảnh, nhãn gồm tên – giá trị – phần trăm đặt trong hoặc ngoài lát.
    Phối cảnh, bề dày khối, chỗ đặt nhãn đo trên PDF của Word (góc nghiêng 30°, vùng vẽ đặt tay). */
function pieRich(spec: ChartSpec, vals: number[], sum: number, col: (i: number) => string, box: { l: number; t: number; r: number; b: number }): string {
  const { w, h } = spec, fx = spec.fx ?? {}, lb = fx.lbl, out: string[] = [], over: string[] = [];
  const fs = lb?.fs ?? fx.fs ?? 11, padX = 4, padY = 2, lh = fs * 1.15;
  const LEAD = 0.3; // nhãn ngoài lát: chừa chỗ hai bên khi vùng vẽ để Tự động
  const area = fx.plot ? { l: fx.plot[0] * w, t: fx.plot[1] * h, r: (fx.plot[0] + fx.plot[2]) * w, b: (fx.plot[1] + fx.plot[3]) * h }
    : lb?.out ? { l: box.l + (box.r - box.l) * LEAD / 2, t: box.t + lh * 1.6, r: box.r - (box.r - box.l) * LEAD / 2, b: box.b - lh * 1.6 } : box;
  const W = Math.max(20, area.r - area.l), H = Math.max(20, area.b - area.t);
  const solid = !!fx.tilt && spec.type === 'pie';
  // phối cảnh: máy ảnh cách tâm 4,81 lần bán kính, góc nhìn 0,923 × góc nghiêng, khối dày 0,235 bán kính
  const th = solid ? (Math.min(80, Math.max(5, fx.tilt!)) * 0.923 * Math.PI) / 180 : Math.PI / 2, sn = Math.sin(th), cs = Math.cos(th), D = 4.81, T = solid ? 0.235 : 0;
  const proj = (x: number, z: number, y: number) => { const k = solid ? D / (D - z * cs + y * sn) : 1; return [x * k, (z * sn + y * cs) * k]; };
  const up = -proj(0, -1, 0)[1], dn = proj(0, 1, T)[1], half = solid ? D / Math.sqrt(D * D - cs * cs) : 1;
  const K = Math.max(8, Math.min((H * (fx.plot ? 0.976 : 0.94)) / (up + dn), (W * (fx.plot ? 1 : 0.94)) / (2 * half)));
  const cx = (area.l + area.r) / 2, cy = (area.t + area.b) / 2 + (K * (up - dn)) / 2;
  const P = (a: number, y = 0, rr = 1) => { const [x, v] = proj(rr * Math.sin(a), -rr * Math.cos(a), y); return [cx + x * K, cy + v * K]; };
  const pt = (q: number[]) => `${q[0].toFixed(1)} ${q[1].toFixed(1)}`;
  const arc = (a: number, b: number, y = 0, rr = 1) => { const n = Math.max(2, Math.ceil(Math.abs(b - a) / 0.09)); return Array.from({ length: n + 1 }, (_, i) => pt(P(a + ((b - a) * i) / n, y, rr))); };
  const r0 = spec.type === 'donut' ? (fx.hole ?? 50) / 100 : 0;
  let a = 0;
  vals.forEach((v, i) => {
    const f = Math.max(0, v || 0) / sum; if (!f) return;
    const b = a + f * Math.PI * 2, c = col(i), tip = `<title>${esc(spec.cats[i] ?? '')}: ${fmt(v)} (${Math.round(f * 100)}%)</title>`;
    if (solid) {
      // thành khối: chỉ phần quay về phía người xem; nền sáng bên trái, tối dần sang phải
      const s = Math.max(a, Math.PI * 0.44), e = Math.min(b, Math.PI * 1.56);
      if (e > s) {
        const hexc = /^#[0-9a-f]{6}$/i.test(c), n = Math.max(1, Math.ceil((e - s) / 0.12));
        for (let k = 0; k < n; k++) {
          const p = s + ((e - s) * k) / n, q = s + ((e - s) * (k + 1)) / n + (k < n - 1 ? 0.01 : 0), m = (p + q) / 2;
          out.push(`<path d="M${arc(p, q).join(' L')} L${arc(q, p, T).join(' L')} Z" fill="${hexc ? shade(c, 0.4 + 0.45 * Math.min(1, Math.max(0, (m - Math.PI * 0.85) / (Math.PI * 0.6)))) : c}"/>`);
        }
      }
    }
    const edge = r0 ? `M${arc(a, b).join(' L')} L${arc(b, a, 0, r0).join(' L')} Z` : f >= 0.9999 ? `M${arc(0, Math.PI * 2).join(' L')} Z` : `M${pt(P(0, 0, 0))} L${arc(a, b).join(' L')} Z`;
    over.push(`<path d="${edge}" fill="${c}" stroke="${SURF}" stroke-width="${solid ? 1 : 2}" stroke-linejoin="round">${tip}</path>`);
    a = b;
  });
  if (spec.labels) {
    a = 0;
    vals.forEach((v, i) => {
      const f = Math.max(0, v || 0) / sum; if (!f) return;
      const m = a + f * Math.PI; a += f * Math.PI * 2;
      const any = lb && (lb.cat || lb.val || lb.pct);
      const pct = Math.round(f * 100) + '%';
      const parts = !any ? [pct] : [lb.cat ? spec.cats[i] ?? '' : '', lb.val ? (lb.fmt && lb.fmt !== 'General' ? formatNumber(v, lb.fmt).text : fmt(v)) : '', lb.pct ? pct : ''].filter(Boolean);
      const txt = parts.join(lb?.sep ?? '; ');
      const wOf = (t: string) => textW(t, fs, lb?.font, lb?.b);
      const lines: string[] = [];
      for (const word of txt.split(/ +|\n/)) { const cur = lines[lines.length - 1]; if (cur != null && wOf(cur + ' ' + word) <= w * 0.2 - 2 * padX) lines[lines.length - 1] = cur + ' ' + word; else lines.push(word); }
      const bw = Math.max(...lines.map(wOf)) + 2 * padX, bh = lines.length * lh + 2 * padY;
      const off = lb?.off?.[i], outside = lb?.out || !!off;
      const tip = P(m);
      let x: number, y: number;
      if (outside) {
        // ô nhãn chạm mép lát: gần đỉnh/đáy thì đặt trên/dưới, hai bên thì lệch hẳn ra ngoài
        const c2 = Math.min(1, Math.cos(m) ** 2 * 1.1) * Math.sign(Math.cos(m));
        x = tip[0] + (bw / 2) * 1.06 * Math.max(-1, Math.min(1, 6 * Math.sin(m)));
        y = tip[1] - (bh / 2) * 1.12 * c2;
      } else { const q = P(m, 0, r0 ? (1 + r0) / 2 : 0.64); x = q[0]; y = q[1]; if (!any && f <= 0.04) return; }
      if (off) { x += off[0] * w; y += off[1] * h; }
      x = Math.max(bw / 2 + 2, Math.min(w - bw / 2 - 2, x)); y = Math.max(bh / 2 + 2, Math.min(h - bh / 2 - 2, y));
      const L = x - bw / 2, R = x + bw / 2, U = y - bh / 2, B = y + bh / 2;
      if (lb?.bg || lb?.line) {
        // ô nhãn; loại "chú thích" có đuôi nhọn chỉ vào mép lát (hình wedgeRectCallout)
        const inside = tip[0] > L && tip[0] < R && tip[1] > U && tip[1] < B;
        let d = `M${L} ${U} H${R} V${B} H${L} Z`;
        if (lb.call && !inside) {
          const T2 = tip.map((n) => n.toFixed(1)).join(' '), dx = (tip[0] - x) / bw, dy = (tip[1] - y) / bh;
          if (Math.abs(dx) > Math.abs(dy)) { const y1 = U + bh * (dy > 0 ? 7 / 12 : 1 / 6), y2 = y1 + bh / 4; d = dx < 0 ? `M${L} ${U} H${R} V${B} H${L} V${y2} L${T2} L${L} ${y1} Z` : `M${L} ${U} H${R} V${y1} L${T2} L${R} ${y2} V${B} H${L} Z`; }
          else { const x1 = L + bw * (dx > 0 ? 7 / 12 : 1 / 6), x2 = x1 + bw / 4; d = dy < 0 ? `M${L} ${U} H${x1} L${T2} L${x2} ${U} H${R} V${B} H${L} Z` : `M${L} ${U} H${R} V${B} H${x2} L${T2} L${x1} ${B} H${L} Z`; }
        }
        over.push(`<path d="${d}" fill="${lb.bg ?? 'none'}" stroke="${lb.line ?? 'none'}" stroke-width="1"/>`);
      }
      const ink = lb?.ink ?? fx.lblColor ?? (outside || lb?.bg ? fx.ink ?? INK : '#fff');
      lines.forEach((t, k) => over.push(`<text x="${x.toFixed(1)}" y="${(U + padY + lh * k + fs * 0.93).toFixed(1)}" text-anchor="middle" font-size="${fs}" font-weight="${lb?.b || !any ? 700 : 400}"${fontAttr(lb?.font)} fill="${ink}">${esc(t)}</text>`));
    });
  }
  return out.concat(over).join('');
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
  const tt = fx.tt, ttFs = tt?.fs ?? 14;
  const titleH = spec.title ? (tt ? Math.max(30, ttFs * 1.2 + 11) : 30) : 8;
  const legH = showLegend && (spec.legend === 'bottom' || spec.legend === 'top') ? 26 : 0;
  const legW = showLegend && spec.legend === 'right' ? 120 : 0;
  const out: string[] = [];
  out.push(`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="Arial, sans-serif" role="img" aria-label="${esc(spec.title || 'Biểu đồ')}">`);
  if (fx.bg !== 'none') out.push(`<rect width="${w}" height="${h}" fill="${fx.bg ?? SURF}"/>`);
  if (fx.frame) out.push(`<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="${fx.frame === 'round' ? 8 : 0}" fill="none" stroke="#D9D9D9"/>`);
  if (spec.title) out.push(`<text x="${w / 2}" y="${tt ? (9 + ttFs * 0.95).toFixed(1) : 20}" text-anchor="middle" font-size="${ttFs}" font-weight="${tt && !tt.b ? 400 : 700}"${fontAttr(tt?.font)} fill="${tt?.ink ?? INK}">${esc(spec.title)}</text>`);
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
  const horizT = spec.type === 'bar';
  const bottom = h - (spec.legend === 'bottom' ? legH : 0) - 8;
  const sideT = horizT ? fx.xTitle : fx.yTitle, footT = horizT ? fx.yTitle : fx.xTitle; // thanh ngang: trục danh mục nằm dọc
  const left = 8 + (sideT && !pie ? 18 : 0), right = w - legW - 10;

  if (pie) {
    // vành khuyên nhiều chuỗi: mỗi chuỗi một vành, chuỗi đầu ở trong cùng (như Office); biểu đồ tròn chỉ vẽ chuỗi đầu
    const rings = spec.type === 'donut' ? spec.series.filter((q) => q.values.some((v) => v > 0)) : [];
    const many = rings.length > 1;
    const vals = spec.series[0]?.values ?? [];
    const sum = vals.reduce((a, b) => a + Math.max(0, b || 0), 0) || 1;
    if (fx.tilt && spec.type === 'pie' || (fx.lbl && !many)) { out.push(pieRich(spec, vals, sum, (i) => col[i % col.length], { l: left, t: top, r: right, b: bottom }), '</svg>'); return out.join(''); }
    const cx = (left + right) / 2, cy = (top + bottom) / 2, R = Math.max(10, Math.min(right - left, bottom - top) / 2 - 6);
    const R0 = spec.type === 'donut' ? R * (many ? Math.min(0.5, (fx.hole ?? 50) / 100) : fx.hole != null ? fx.hole / 100 : 0.58) : 0;
    const ring = (vals: number[], sum: number, r0: number, r: number, name: string) => { let a = -Math.PI / 2; vals.forEach((v, i) => {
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
      out.push(`<path d="${d}" fill="${col[i % col.length]}" stroke="${SURF}" stroke-width="2" fill-rule="evenodd"><title>${name ? esc(name) + ' – ' : ''}${esc(spec.cats[i] ?? '')}: ${fmt(v)} (${Math.round(f * 100)}%)</title></path>`);
      if (spec.labels && f > 0.04) {
        const mid = (a + a2) / 2, lr = r0 ? (r + r0) / 2 : r * 0.64;
        out.push(`<text x="${cx + lr * Math.cos(mid)}" y="${cy + lr * Math.sin(mid) + 4}" text-anchor="middle" font-size="11" font-weight="700" fill="#fff">${Math.round(f * 100)}%</text>`);
      }
      a = a2;
    }); };
    if (many) { const th = (R - R0) / rings.length; rings.forEach((q, k) => ring(q.values, q.values.reduce((x, v) => x + Math.max(0, v || 0), 0) || 1, R0 + th * k, R0 + th * (k + 1), q.name)); }
    else ring(vals, sum, R0, R, '');
    if (R0 && !many && !fx.noTotal) out.push(`<text x="${cx}" y="${cy + 5}" text-anchor="middle" font-size="15" font-weight="700" fill="${INK}">${fmt(sum)}</text>`);
    out.push('</svg>');
    return out.join('');
  }

  const S = spec.series, C = spec.cats;
  const horiz = spec.type === 'bar';
  const stacked = spec.type === 'colStack' || (horiz && !!fx.stack);
  const scatter = spec.type === 'scatter';
  let maxV = 0, minV = 0;
  if (stacked) C.forEach((_, i) => { maxV = Math.max(maxV, S.reduce((a, s) => a + Math.max(0, s.values[i] || 0), 0)); minV = Math.min(minV, S.reduce((a, s) => a + Math.min(0, s.values[i] || 0), 0)); });
  else S.forEach((s) => s.values.forEach((v) => { maxV = Math.max(maxV, v || 0); minV = Math.min(minV, v || 0); }));
  const ax = axisScale(minV, maxV), vmax = ax.max, vmin = ax.min;
  const ticks = Math.max(1, Math.round((vmax - vmin) / ax.unit));
  const cfs = fx.fs ?? 11, vfs = fx.fs ?? 10.5, lfs = fx.fs ? fx.fs * 0.95 : 10;
  const valAx = !fx.noValAx;
  const labW = horiz ? Math.min(w * 0.4, 10 + Math.max(...C.map((c) => c.length)) * cfs * 0.56) : valAx ? Math.max(34, 8 + fmt(vmax).length * 6.6) : 6;
  // KB-224: nhãn danh mục dài hơn bề rộng một cột thì xuống dòng theo từ như PowerPoint, Excel, không bỏ bớt nhãn; nhiều dòng quá gần nửa biểu đồ thì thu nhỏ chữ nhãn
  const band0 = (right - left - labW) / Math.max(1, C.length), maxArea = (bottom - top) * 0.45;
  const wrapAt = (f: number) => { const per = Math.floor((band0 - 6) / (f * 0.6)); if (per < 3 || !C.every((c) => c.split(/\s+/).every((x) => x.length <= per + 1))) return null;
    return C.map((c) => { const ls: string[] = []; for (const x of c.split(/\s+/).filter(Boolean)) { const l = ls.length ? ls[ls.length - 1] : null; if (l !== null && (l + ' ' + x).length <= per) ls[ls.length - 1] = l + ' ' + x; else ls.push(x); } return ls; }); };
  let wrapped: string[][] | null = null, cf = cfs;
  if (!horiz && spec.type !== 'scatter' && C.some((c) => c.length * cfs * 0.6 > band0 - 6))
    for (let f = cfs; f >= Math.min(cfs, 6); f -= 0.5) { const w0 = wrapAt(f); if (w0 && Math.max(...w0.map((l) => l.length)) * f * 1.15 <= maxArea) { wrapped = w0; cf = f; break; } }
  const catLines = wrapped ? Math.max(1, ...wrapped.map((l) => l.length)) : 1;
  const px0 = left + labW, px1 = right, py0 = top + 4, py1 = bottom - (horiz && !valAx ? 4 : Math.max(20, (horiz ? vfs : cfs) * 1.2 + 2)) - (wrapped ? catLines * cf * 1.15 - cfs * 1.2 : 0) - (footT ? 16 : 0);
  if (footT) out.push(`<text x="${(px0 + px1) / 2}" y="${bottom - 1}" text-anchor="middle" font-size="${FS}" font-weight="700" fill="${INKc}">${esc(footT)}</text>`);
  if (sideT) out.push(`<text transform="rotate(-90 14 ${(py0 + py1) / 2})" x="14" y="${(py0 + py1) / 2 + 4}" text-anchor="middle" font-size="${FS}" font-weight="700" fill="${INKc}">${esc(sideT)}</text>`);
  const scaleV = (v: number) => (horiz ? px0 + ((v - vmin) / (vmax - vmin)) * (px1 - px0) : py1 - ((v - vmin) / (vmax - vmin)) * (py1 - py0));
  // grid + value axis labels
  const axY = (fs: number) => py1 + Math.max(14, fs * 0.95 + 3); // chữ dưới trục: cỡ lớn (trang chiếu 18 pt) không đè lên trục
  // trục giá trị thấp (nhãn danh mục chiếm chỗ): nhãn số cách quãng cho khỏi đè nhau
  const vStep = horiz ? 1 : Math.max(1, Math.ceil((vfs * 1.2) / Math.max(1, (py1 - py0) / ticks)));
  for (let t = 0; t <= ticks; t++) {
    const v = vmin + ((vmax - vmin) * t) / ticks;
    const p = scaleV(v);
    if (horiz) {
      if (spec.grid || (t === 0 && valAx)) out.push(`<line x1="${p}" y1="${py0}" x2="${p}" y2="${py1}" stroke="${t === 0 ? INK2 : GRID}" stroke-width="1"/>`);
      if (valAx) out.push(`<text x="${p}" y="${axY(vfs)}" text-anchor="middle" font-size="${vfs}" fill="${INK2}">${fmt(v)}</text>`);
    } else {
      if (spec.grid || (v === 0 && valAx)) out.push(`<line x1="${px0}" y1="${p}" x2="${px1}" y2="${p}" stroke="${v === 0 ? INK2 : GRID}" stroke-width="1"/>`);
      if (valAx && !(t % vStep)) out.push(`<text x="${px0 - 6}" y="${p + Math.max(4, vfs * 0.36)}" text-anchor="end" font-size="${vfs}" fill="${INK2}">${fmt(v)}</text>`);
    }
  }
  const n = Math.max(1, C.length);
  const band = ((horiz ? py1 - py0 : px1 - px0) / n);
  // thanh ngang: danh mục đầu tiên ở dưới cùng
  // phân tán: hoành độ theo giá trị X khi mọi mục là số (không cách đều theo thứ tự)
  const xs = scatter ? C.map((c) => (/^\s*-?[\d.,]+\s*$/.test(c) ? Number(c.replace(/\.(?=\d{3}\b)/g, '').replace(',', '.')) : NaN)) : [];
  const xOk = scatter && xs.length > 0 && xs.every((x) => isFinite(x)), xa = xOk ? axisScale(Math.min(0, ...xs), Math.max(...xs)) : null;
  const xAt = (i: number) => (xa ? px0 + ((xs[i] - xa.min) / (xa.max - xa.min)) * (px1 - px0) : px0 + band * (i + 0.5));
  // nhiều mục: chỉ ghi nhãn cách quãng cho khỏi đè nhau
  const labStep = wrapped ? 1 : horiz ? Math.max(1, Math.ceil((cfs * 1.15) / band)) : Math.max(1, Math.ceil((Math.max(1, ...C.map((c) => c.length)) * cfs * 0.55 + 4) / band));
  const slot = (i: number) => (horiz ? py0 + band * (n - 1 - i) : px0 + band * i);
  if (xa) for (let k = 0, m = Math.max(1, Math.round((xa.max - xa.min) / xa.unit)); k <= m; k++) { const v = xa.min + ((xa.max - xa.min) * k) / m; out.push(`<text x="${px0 + ((px1 - px0) * k) / m}" y="${axY(cfs)}" text-anchor="middle" font-size="${cfs}" fill="${INKc}">${fmt(v)}</text>`); }
  else C.forEach((c, i) => {
    if (i % labStep) return;
    const mid = slot(i) + band / 2;
    if (horiz) out.push(`<text x="${px0 - 6}" y="${mid + cfs * 0.36}" text-anchor="end" font-size="${cfs}" fill="${INKc}">${esc(c)}</text>`);
    else if (wrapped) out.push(`<text x="${mid}" y="${axY(cf)}" text-anchor="middle" font-size="${cf}" fill="${INKc}">${wrapped[i].map((l, k) => `<tspan x="${mid}" dy="${k ? cf * 1.15 : 0}">${esc(l)}</tspan>`).join('')}</text>`);
    else out.push(`<text x="${mid}" y="${axY(cfs)}" text-anchor="middle" font-size="${cfs}" fill="${INKc}">${esc(c)}</text>`);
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
    const file = fx.gap != null;
    C.forEach((c, i) => {
      let acc = 0, neg = 0;
      const s0 = slot(i) + (band - bw) / 2;
      const segs = S.map((s, si) => ({ v: s.values[i] || 0, si, name: s.name })).filter((x) => x.v !== 0);
      segs.forEach((g, k) => {
        if (g.v < 0) { // phần âm chồng xuống dưới trục 0
          const p = scaleV(neg), q = scaleV(neg + g.v), f2 = col[g.si % col.length], tp = `<title>${esc(g.name)} · ${esc(c)}: ${fmt(g.v)}</title>`; neg += g.v;
          out.push(`<rect x="${horiz ? q : s0}" y="${horiz ? s0 : p}" width="${horiz ? p - q : bw}" height="${horiz ? bw : q - p}" fill="${f2}">${tp}</rect>`);
          if (spec.labels && Math.abs(q - p) > 14) out.push(`<text x="${horiz ? (p + q) / 2 : s0 + bw / 2}" y="${horiz ? s0 + bw / 2 + 4 : (p + q) / 2 + 4}" text-anchor="middle" font-size="${lfs}" fill="${fx.lblColor ?? '#fff'}">${lbl(g.v)}</text>`);
          return;
        }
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
      if (spec.labels && !file && !neg) out.push(horiz ? `<text x="${scaleV(acc) + 4}" y="${s0 + bw / 2 + 4}" font-size="10" fill="${INK}">${fmt(acc)}</text>` : `<text x="${s0 + bw / 2}" y="${scaleV(acc) - 4}" text-anchor="middle" font-size="10" fill="${INK}">${fmt(acc)}</text>`);
    });
  } else {
    // đường, vùng, phân tán
    S.forEach((s, si) => {
      const c = col[si % col.length];
      const pts = C.map((_, i) => [xAt(i), scaleV(s.values[i] || 0)] as const);
      const gap = new Set(spec.type === 'area' ? [] : s.gaps ?? []);
      if (spec.type === 'area') {
        out.push(`<path d="M${pts[0][0]} ${z} ${pts.map((p) => `L${p[0]} ${p[1]}`).join(' ')} L${pts[pts.length - 1][0]} ${z} Z" fill="${c}" fill-opacity="0.22"/>`);
      }
      // mỗi điểm một màu: đoạn đường kết thúc ở điểm nào mang màu điểm đó (như Office)
      if (!scatter && byPt) pts.slice(1).forEach((p, i) => gap.has(i) || gap.has(i + 1) ? 0 : out.push(`<line x1="${pts[i][0]}" y1="${pts[i][1]}" x2="${p[0]}" y2="${p[1]}" stroke="${ptCol(i + 1)}" stroke-width="2" stroke-linecap="round"/>`));
      else if (!scatter) pts.reduce<(readonly [number, number])[][]>((a, p, i) => { if (gap.has(i)) a.push([]); else a[a.length - 1].push(p); return a; }, [[]]).filter((g) => g.length > 1).forEach((g) => out.push(`<polyline points="${g.map((p) => p.join(',')).join(' ')}" fill="none" stroke="${c}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`));
      pts.forEach((p, i) => {
        if (gap.has(i)) return;
        if (spec.labels) out.push(`<text x="${p[0]}" y="${p[1] - 9}" text-anchor="middle" font-size="10" fill="${INK}">${fmt(s.values[i] || 0)}</text>`);
        if (fx.noMarker) return;
        out.push(`<circle cx="${p[0]}" cy="${p[1]}" r="${scatter ? 5 : 4}" fill="${byPt ? ptCol(i) : c}" stroke="${SURF}" stroke-width="2"><title>${esc(s.name)} · ${esc(C[i])}: ${fmt(s.values[i] || 0)}</title></circle>`);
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
/** Ô nhập số của bảng dữ liệu: gõ được dấu âm, dấu phẩy thập phân; để trống = không có số liệu */
function NumIn(p: { value: number | null; onChange: (v: number | null) => void }) {
  const show = (v: number | null) => (v === null ? '' : String(v).replace('.', ','));
  const [t, setT] = useState<string | null>(null);
  return <input inputMode="decimal" value={t ?? show(p.value)} onBlur={() => setT(null)} onChange={(e) => {
    const x = e.target.value; setT(x);
    if (!x.trim()) return p.onChange(null);
    const n = Number(/^-?\d+\.\d{1,2}$/.test(x.trim()) ? x : x.replace(/\./g, '').replace(',', '.')); if (isFinite(n)) p.onChange(n);
  }} />;
}

export function ChartDialog(p: { init?: ChartSpec; edit?: boolean; /** PivotChart: số liệu lấy từ PivotTable, không sửa ở đây */ pivot?: boolean; theme: string[]; onClose: () => void; onDone: (s: ChartSpec) => void }) {
  const editing = p.edit ?? !!p.init;
  const [s, setS] = useState<ChartSpec>(() => JSON.parse(JSON.stringify(p.init ?? DEFAULT_CHART)));
  const up = (f: (x: ChartSpec) => void) => setS((o) => { const n: ChartSpec = JSON.parse(JSON.stringify(o)); f(n); return n; });
  const pie = s.type === 'pie' || s.type === 'donut';
  const shownSeries = s.series;
  return (
    <Dialog title={editing ? 'Sửa biểu đồ' : 'Chèn biểu đồ'} onClose={p.onClose} width={940}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onDone(s)}>{editing ? 'Cập nhật' : 'Chèn'}</button></>}>
      <div className="ch-dlg">
        <div className="ch-types">
          {CHART_TYPES.filter((t) => !p.pivot || t.id !== 'scatter').map((t) => (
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
            {!pie && <label className="field">Tên trục giá trị<input value={s.fx?.yTitle ?? ''} onChange={(e) => up((x) => { x.fx = { ...x.fx, yTitle: e.target.value || undefined }; if (!Object.values(x.fx).some((v) => v !== undefined)) delete x.fx; })} /></label>}
            {!pie && <label className="field">Tên trục danh mục<input value={s.fx?.xTitle ?? ''} onChange={(e) => up((x) => { x.fx = { ...x.fx, xTitle: e.target.value || undefined }; if (!Object.values(x.fx).some((v) => v !== undefined)) delete x.fx; })} /></label>}
            <label className="check"><input type="checkbox" checked={s.labels} onChange={(e) => up((x) => { x.labels = e.target.checked; })} /> Nhãn dữ liệu</label>
            <label className="check"><input type="checkbox" checked={s.grid} onChange={(e) => up((x) => { x.grid = e.target.checked; })} /> Đường lưới</label>
          </div>
        </div>
        {p.pivot ? <p className="muted small">Số liệu của biểu đồ lấy từ PivotTable. Đổi trường trong ngăn Trường PivotTable, lọc bằng nút trường trên biểu đồ.</p> : <div className="ch-data">
          <div className="ch-data-h"><b>Dữ liệu</b>{s.type === 'pie' && s.series.length > 1 && <span className="muted small"> · biểu đồ tròn vẽ chuỗi đầu tiên, các chuỗi khác vẫn được giữ</span>}
            <span className="sp" />
            <button className="btn" onClick={() => up((x) => { x.cats.push('Mục ' + (x.cats.length + 1)); x.series.forEach((r) => r.values.push(0)); })}><Plus size={13} /> Hàng</button>
            <button className="btn" disabled={s.cats.length <= 1} onClick={() => up((x) => { x.cats.pop(); x.series.forEach((r) => { r.values.pop(); if (r.gaps) r.gaps = r.gaps.filter((k) => k < x.cats.length); }); })}><Minus size={13} /> Hàng</button>
            <button className="btn" disabled={s.series.length >= 8} onClick={() => up((x) => { x.series.push({ name: 'Chuỗi ' + (x.series.length + 1), values: x.cats.map(() => 0) }); })}><Plus size={13} /> Chuỗi</button>
            <button className="btn" disabled={s.series.length <= 1} onClick={() => up((x) => { x.series.pop(); })}><Minus size={13} /> Chuỗi</button>
          </div>
          <div className="ch-grid-wrap">
            <table className="ch-grid">
              <thead><tr><th />{shownSeries.map((r, si) => <th key={si}><input value={r.name} onChange={(e) => up((x) => { x.series[si].name = e.target.value; })} /></th>)}</tr></thead>
              <tbody>
                {s.cats.map((c, i) => (
                  <tr key={i}>
                    <th><input value={c} onChange={(e) => up((x) => { x.cats[i] = e.target.value; })} /></th>
                    {shownSeries.map((r, si) => <td key={si}><NumIn value={r.gaps?.includes(i) ? null : r.values[i] ?? 0} onChange={(v) => up((x) => { const q = x.series[si]; q.values[i] = v ?? 0; const g = (q.gaps ?? []).filter((k) => k !== i); if (v === null) g.push(i); if (g.length) q.gaps = g.sort((a, b) => a - b); else delete q.gaps; })} /></td>)}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <p className="muted small">Để trống một ô nếu không có số liệu. Bấm đúp vào biểu đồ để sửa lại.</p>
        </div>}
      </div>
    </Dialog>
  );
}
