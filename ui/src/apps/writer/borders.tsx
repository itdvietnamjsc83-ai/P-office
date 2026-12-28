import { artSig } from './pgborders';
import { WORD_ARTS, type ArtDef } from './border-arts';
import { ColorField } from '../../shell/colors';
import { useEffect, useRef, useState, type ReactNode } from 'react';
import { Dialog } from '../../shell/ui';
import { initObj, ObjBorderPane, ObjShadePane, type ObjCtx, type ObjState } from './obj-borders';

/* =====================================================================
   Viền trang: kiểu nét, viền họa tiết, họa tiết góc, khung mẫu
   Vẽ bằng SVG theo kích thước thật của trang (px)
   ===================================================================== */

export type LineStyle =
  | 'single' | 'dotted' | 'dashed' | 'dashSmall' | 'dashDot' | 'dashDotDot' | 'double' | 'triple'
  | 'thickThinS' | 'thinThickS' | 'thinThickThinS'
  | 'thickThinM' | 'thinThickM' | 'thinThickThinM'
  | 'thickThinL' | 'thinThickL' | 'thinThickThinL'
  | 'wave' | 'doubleWave' | 'dashStroked' | 'emboss3d' | 'engrave3d' | 'outset' | 'inset';

export const LINE_STYLES: { id: LineStyle; label: string }[] = [
  { id: 'single', label: 'Nét đơn' },
  { id: 'dotted', label: 'Chấm' },
  { id: 'dashSmall', label: 'Gạch ngắn' },
  { id: 'dashed', label: 'Gạch dài' },
  { id: 'dashDot', label: 'Gạch – chấm' },
  { id: 'dashDotDot', label: 'Gạch – chấm – chấm' },
  { id: 'double', label: 'Nét đôi' },
  { id: 'triple', label: 'Nét ba' },
  { id: 'thickThinS', label: 'Đậm ngoài, mảnh trong (hở nhỏ)' },
  { id: 'thinThickS', label: 'Mảnh ngoài, đậm trong (hở nhỏ)' },
  { id: 'thinThickThinS', label: 'Mảnh – đậm – mảnh (hở nhỏ)' },
  { id: 'thickThinM', label: 'Đậm ngoài, mảnh trong (hở vừa)' },
  { id: 'thinThickM', label: 'Mảnh ngoài, đậm trong (hở vừa)' },
  { id: 'thinThickThinM', label: 'Mảnh – đậm – mảnh (hở vừa)' },
  { id: 'thickThinL', label: 'Đậm ngoài, mảnh trong (hở lớn)' },
  { id: 'thinThickL', label: 'Mảnh ngoài, đậm trong (hở lớn)' },
  { id: 'thinThickThinL', label: 'Mảnh – đậm – mảnh (hở lớn)' },
  { id: 'wave', label: 'Gợn sóng' },
  { id: 'doubleWave', label: 'Gợn sóng đôi' },
  { id: 'dashStroked', label: 'Gạch xiên' },
  { id: 'emboss3d', label: 'Nổi 3-D' },
  { id: 'engrave3d', label: 'Chìm 3-D' },
  { id: 'outset', label: 'Lồi' },
  { id: 'inset', label: 'Lõm' },
];

export const WIDTHS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];

export type Setting = 'none' | 'box' | 'shadow' | '3d' | 'custom';
export interface PageBorder {
  setting: Setting;
  line: LineStyle;
  color: string;
  width: number; // pt
  art: string | null; // viền họa tiết thay cho nét
  artWidth: number; // pt
  corner: string | null; // họa tiết ở 4 góc
  sides: { t: boolean; r: boolean; b: boolean; l: boolean };
  measure: 'edge' | 'text';
  offset: number; // pt – khoảng cách tới mép giấy hoặc tới chữ
  offsets?: { t: number; r: number; b: number; l: number }; // pt – từng cạnh (tệp Word: w:space mỗi cạnh)
  pages?: 'all' | 'first' | 'notFirst'; // w:display – mọi trang / chỉ trang đầu / trừ trang đầu của section
  wordArt?: { val: string; sz: number; sig: string }; // viền họa tiết gốc của Word (vd. basicWideInline); sig = nét đang dùng để vẽ thay
}

export const NO_BORDER: PageBorder = {
  setting: 'none', line: 'single', color: '#000000', width: 1.5, art: null, artWidth: 16, corner: null,
  sides: { t: true, r: true, b: true, l: true }, measure: 'edge', offset: 24,
};

const PT = 96 / 72;

/* ---------- Kiểu nét: danh sách nét song song, tính từ mép ngoài vào trong ---------- */
type Stroke = { d: number; w: number; dash?: string; cap?: 'butt' | 'round' | 'square'; tone?: 'light' | 'dark' | 'outer' | 'inner'; wave?: boolean };
/* Kích thước nét ghép của Word, đo trên bản in PDF (viền trang sz 18 = 2,25 pt: nét dày 3 px, khe 1,5 px, nét mảnh 1,5 px):
   w:sz là bề dày nét DÀY; khe vừa = nửa nét dày, nét mảnh = nửa nét dày; khe nhỏ: khe và nét mảnh cố định 0,75 pt; khe lớn: nét dày 1,5 pt,
   nét mảnh 0,75 pt, khe = w:sz. Nét đôi/ba: mỗi nét và mỗi khe đều bằng w:sz. k: tỉ lệ (hình thu nhỏ; giữ bề dày tối thiểu cho dễ nhìn) */
export function strokesFor(style: LineStyle, wPt: number, k = 1): { list: Stroke[]; total: number } {
  const w = Math.max(0.6, wPt * PT), min = k < 1 ? 0.7 : 0.5, px = (pt: number) => Math.max(min, pt * PT * k);
  const half = Math.max(min, w / 2), t75 = px(0.75), t15 = k < 1 ? Math.max(1.4, px(1.5)) : px(1.5), W1 = k < 1 ? Math.max(1.4, w) : w;
  const stack = (ws: number[], gaps: number[]): Stroke[] => {
    let d = 0;
    return ws.map((x, i) => {
      const s = { d: d + x / 2, w: x, cap: 'square' as const };
      d += x + (gaps[i] ?? 0);
      return s;
    });
  };
  const sum = (l: Stroke[]) => (l.length ? l[l.length - 1].d + l[l.length - 1].w / 2 : 0);
  let list: Stroke[];
  switch (style) {
    case 'dotted': list = [{ d: w / 2, w, dash: `0 ${w * 2.2}`, cap: 'round' }]; break;
    case 'dashSmall': list = [{ d: w / 2, w, dash: `${w * 3 + 2} ${w * 2 + 2}`, cap: 'butt' }]; break;
    case 'dashed': list = [{ d: w / 2, w, dash: `${w * 6 + 5} ${w * 3 + 3}`, cap: 'butt' }]; break;
    case 'dashDot': list = [{ d: w / 2, w, dash: `${w * 6 + 4} ${w * 2 + 2} ${w + 1} ${w * 2 + 2}`, cap: 'butt' }]; break;
    case 'dashDotDot': list = [{ d: w / 2, w, dash: `${w * 6 + 4} ${w * 2 + 2} ${w + 1} ${w * 2 + 2} ${w + 1} ${w * 2 + 2}`, cap: 'butt' }]; break;
    case 'double': list = stack([w, w], [Math.max(k < 1 ? 1 : 0.6, w)]); break;
    case 'triple': list = stack([w, w, w], [Math.max(k < 1 ? 1 : 0.6, w), Math.max(k < 1 ? 1 : 0.6, w)]); break;
    case 'thickThinS': list = stack([W1, t75], [t75]); break;
    case 'thinThickS': list = stack([t75, W1], [t75]); break;
    case 'thinThickThinS': list = stack([t75, W1, t75], [t75, t75]); break;
    case 'thickThinM': list = stack([W1, half], [half]); break;
    case 'thinThickM': list = stack([half, W1], [half]); break;
    case 'thinThickThinM': list = stack([half, W1, half], [half, half]); break;
    case 'thickThinL': list = stack([t15, t75], [W1]); break;
    case 'thinThickL': list = stack([t75, t15], [W1]); break;
    case 'thinThickThinL': list = stack([t75, t15, t75], [W1, W1]); break;
    case 'wave': list = [{ d: w * 1.5 + 2, w: Math.max(0.8, w * 0.7), wave: true }]; break;
    case 'doubleWave': list = [{ d: w * 1.5 + 2, w: Math.max(0.8, w * 0.6), wave: true }, { d: w * 1.5 + 2 + Math.max(3, w * 2.2), w: Math.max(0.8, w * 0.6), wave: true }]; break;
    case 'dashStroked': list = [{ d: w, w: w * 2, dash: `${w * 1.2 + 1} ${w * 1.2 + 1}`, cap: 'butt' }]; break;
    case 'emboss3d': list = [{ ...stack([w * 1.2], [])[0], tone: 'light' }, { d: w * 1.2 + w * 0.6, w: w * 1.2, cap: 'square', tone: 'dark' }]; break;
    case 'engrave3d': list = [{ ...stack([w * 1.2], [])[0], tone: 'dark' }, { d: w * 1.2 + w * 0.6, w: w * 1.2, cap: 'square', tone: 'light' }]; break;
    case 'outset': list = [{ d: w, w: w * 2, cap: 'square', tone: 'outer' }]; break;
    case 'inset': list = [{ d: w, w: w * 2, cap: 'square', tone: 'inner' }]; break;
    default: list = [{ d: w / 2, w, cap: 'square' }];
  }
  return { list, total: style === 'wave' || style === 'doubleWave' ? sum(list) + w * 1.5 + 2 : sum(list) };
}

/* ---------- Màu sáng/tối cho kiểu 3-D ---------- */
function shade(hex: string, k: number) {
  const n = parseInt(hex.replace('#', '').padEnd(6, '0').slice(0, 6), 16);
  const ch = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((c) => Math.round(k > 0 ? c + (255 - c) * k : c * (1 + k)));
  return '#' + ch.map((c) => c.toString(16).padStart(2, '0')).join('');
}

/* ---------- Viền họa tiết (Art) ---------- */
const star = (cx: number, cy: number, R: number, r: number, n = 5) =>
  Array.from({ length: n * 2 }, (_, i) => {
    const a = (Math.PI / n) * i - Math.PI / 2;
    const rr = i % 2 ? r : R;
    return `${(cx + Math.cos(a) * rr).toFixed(2)},${(cy + Math.sin(a) * rr).toFixed(2)}`;
  }).join(' ');
export const ARTS: ArtDef[] = [
  { id: 'trongdong', label: 'Mặt trời trống đồng', draw: (s, c) => (<g><polygon points={star(s / 2, s / 2, s * 0.46, s * 0.2, 8)} fill={c} /><circle cx={s / 2} cy={s / 2} r={s * 0.13} fill="#fff" /><circle cx={s / 2} cy={s / 2} r={s * 0.07} fill={c} /></g>) },
  { id: 'sen', label: 'Hoa sen', draw: (s, c) => (<g fill={c}><path d={`M${s / 2} ${s * 0.12} C${s * 0.66} ${s * 0.35} ${s * 0.62} ${s * 0.68} ${s / 2} ${s * 0.82} C${s * 0.38} ${s * 0.68} ${s * 0.34} ${s * 0.35} ${s / 2} ${s * 0.12}Z`} /><path d={`M${s * 0.12} ${s * 0.45} C${s * 0.3} ${s * 0.42} ${s * 0.45} ${s * 0.6} ${s * 0.5} ${s * 0.84} C${s * 0.3} ${s * 0.78} ${s * 0.16} ${s * 0.62} ${s * 0.12} ${s * 0.45}Z`} opacity={0.75} /><path d={`M${s * 0.88} ${s * 0.45} C${s * 0.7} ${s * 0.42} ${s * 0.55} ${s * 0.6} ${s * 0.5} ${s * 0.84} C${s * 0.7} ${s * 0.78} ${s * 0.84} ${s * 0.62} ${s * 0.88} ${s * 0.45}Z`} opacity={0.75} /></g>) },
  { id: 'hoamai', label: 'Hoa mai (nhiều màu)', multi: true, draw: (s) => (<g>{[0, 1, 2, 3, 4].map((k) => { const a = (k * 72 - 90) * (Math.PI / 180); return <circle key={k} cx={s / 2 + Math.cos(a) * s * 0.22} cy={s / 2 + Math.sin(a) * s * 0.22} r={s * 0.17} fill="#facc15" stroke="#ca8a04" strokeWidth={0.6} />; })}<circle cx={s / 2} cy={s / 2} r={s * 0.1} fill="#dc2626" /></g>) },
  { id: 'hoa', label: 'Hoa năm cánh', draw: (s, c) => (<g>{[0, 1, 2, 3, 4].map((k) => { const a = (k * 72 - 90) * (Math.PI / 180); return <ellipse key={k} cx={s / 2 + Math.cos(a) * s * 0.22} cy={s / 2 + Math.sin(a) * s * 0.22} rx={s * 0.14} ry={s * 0.2} transform={`rotate(${k * 72} ${s / 2 + Math.cos(a) * s * 0.22} ${s / 2 + Math.sin(a) * s * 0.22})`} fill={c} opacity={0.85} />; })}<circle cx={s / 2} cy={s / 2} r={s * 0.09} fill="#fff" /></g>) },
  { id: 'la', label: 'Lá xanh', draw: (s, c) => (<g><path d={`M${s * 0.1} ${s * 0.85} C${s * 0.15} ${s * 0.3} ${s * 0.55} ${s * 0.1} ${s * 0.92} ${s * 0.1} C${s * 0.9} ${s * 0.5} ${s * 0.6} ${s * 0.85} ${s * 0.1} ${s * 0.85}Z`} fill={c} /><path d={`M${s * 0.12} ${s * 0.83} L${s * 0.8} ${s * 0.22}`} stroke="#fff" strokeWidth={Math.max(0.6, s * 0.04)} /></g>) },
  { id: 'sao', label: 'Sao năm cánh', draw: (s, c) => <polygon points={star(s / 2, s / 2, s * 0.46, s * 0.19)} fill={c} /> },
  { id: 'cham', label: 'Chấm bi', draw: (s, c) => (<g fill={c}><circle cx={s / 2} cy={s / 2} r={s * 0.28} /><circle cx={0} cy={s / 2} r={s * 0.08} /></g>) },
  { id: 'thoi', label: 'Hình thoi', draw: (s, c) => (<g><polygon points={`${s / 2},${s * 0.08} ${s * 0.92},${s / 2} ${s / 2},${s * 0.92} ${s * 0.08},${s / 2}`} fill="none" stroke={c} strokeWidth={Math.max(0.8, s * 0.07)} /><polygon points={`${s / 2},${s * 0.32} ${s * 0.68},${s / 2} ${s / 2},${s * 0.68} ${s * 0.32},${s / 2}`} fill={c} /></g>) },
  { id: 'song', label: 'Sóng nước', draw: (s, c) => (<g fill="none" stroke={c} strokeWidth={Math.max(0.8, s * 0.08)}><path d={`M0 ${s * 0.7} Q${s * 0.25} ${s * 0.2} ${s / 2} ${s * 0.7} T${s} ${s * 0.7}`} /><path d={`M${s * 0.3} ${s * 0.45} a${s * 0.16} ${s * 0.16} 0 1 1 ${s * 0.3} 0`} /></g>) },
  { id: 'may', label: 'Mây cuộn', draw: (s, c) => (<g fill="none" stroke={c} strokeWidth={Math.max(0.8, s * 0.08)} strokeLinecap="round"><path d={`M${s * 0.1} ${s * 0.7} C${s * 0.1} ${s * 0.3} ${s * 0.55} ${s * 0.25} ${s * 0.55} ${s * 0.5} C${s * 0.55} ${s * 0.66} ${s * 0.35} ${s * 0.66} ${s * 0.36} ${s * 0.52}`} /><path d={`M${s * 0.55} ${s * 0.5} C${s * 0.6} ${s * 0.2} ${s * 0.95} ${s * 0.3} ${s * 0.9} ${s * 0.62}`} /></g>) },
  { id: 'tim', label: 'Trái tim', draw: (s, c) => <path d={`M${s / 2} ${s * 0.85} C${s * 0.1} ${s * 0.55} ${s * 0.05} ${s * 0.2} ${s * 0.3} ${s * 0.18} C${s * 0.42} ${s * 0.17} ${s * 0.48} ${s * 0.25} ${s / 2} ${s * 0.32} C${s * 0.52} ${s * 0.25} ${s * 0.58} ${s * 0.17} ${s * 0.7} ${s * 0.18} C${s * 0.95} ${s * 0.2} ${s * 0.9} ${s * 0.55} ${s / 2} ${s * 0.85}Z`} fill={c} /> },
  { id: 'xich', label: 'Mắt xích', draw: (s, c) => <rect x={s * 0.05} y={s * 0.3} width={s * 0.9} height={s * 0.4} rx={s * 0.2} fill="none" stroke={c} strokeWidth={Math.max(0.8, s * 0.09)} /> },
  { id: 'rangcua', label: 'Răng cưa', draw: (s, c) => <polygon points={`0,${s * 0.85} ${s / 2},${s * 0.2} ${s},${s * 0.85}`} fill={c} /> },
  { id: 'meander', label: 'Hồi văn (chữ triện)', draw: (s, c) => <path d={`M0 ${s * 0.85} H${s * 0.85} V${s * 0.15} H${s * 0.25} V${s * 0.6} H${s * 0.6} V${s * 0.4}`} fill="none" stroke={c} strokeWidth={Math.max(0.8, s * 0.09)} /> },
  { id: 'banhxe', label: 'Bánh xe', draw: (s, c) => (<g fill="none" stroke={c} strokeWidth={Math.max(0.7, s * 0.06)}><circle cx={s / 2} cy={s / 2} r={s * 0.36} />{[0, 45, 90, 135].map((a) => <line key={a} x1={s / 2} y1={s * 0.14} x2={s / 2} y2={s * 0.86} transform={`rotate(${a} ${s / 2} ${s / 2})`} />)}</g>) },
  ...WORD_ARTS,
];

/* ---------- Họa tiết góc ---------- */
type CornerDef = { id: string; label: string; draw: (s: number, c: string, sw: number) => ReactNode };
export const CORNERS: CornerDef[] = [
  { id: 'hoavan', label: 'Hoa văn cuộn', draw: (s, c, sw) => (<g fill="none" stroke={c} strokeWidth={sw} strokeLinecap="round"><path d={`M0 ${s} C0 ${s * 0.35} ${s * 0.35} 0 ${s} 0`} /><path d={`M${s * 0.18} ${s * 0.18} C${s * 0.5} ${s * 0.05} ${s * 0.7} ${s * 0.35} ${s * 0.45} ${s * 0.45} C${s * 0.3} ${s * 0.5} ${s * 0.3} ${s * 0.3} ${s * 0.4} ${s * 0.3}`} /><path d={`M${s * 0.18} ${s * 0.18} C${s * 0.05} ${s * 0.5} ${s * 0.35} ${s * 0.7} ${s * 0.45} ${s * 0.45}`} /><circle cx={s * 0.18} cy={s * 0.18} r={sw * 1.6} fill={c} /></g>) },
  { id: 'vuongkep', label: 'Góc vuông kép', draw: (s, c, sw) => (<g fill="none" stroke={c} strokeWidth={sw}><path d={`M0 ${s} V0 H${s}`} /><path d={`M${s * 0.22} ${s * 0.8} V${s * 0.22} H${s * 0.8}`} /><rect x={s * 0.08} y={s * 0.08} width={s * 0.22} height={s * 0.22} fill={c} /></g>) },
  { id: 'luon', label: 'Góc lượn tròn', draw: (s, c, sw) => (<g fill="none" stroke={c} strokeWidth={sw}><path d={`M0 ${s * 0.55} A${s * 0.55} ${s * 0.55} 0 0 1 ${s * 0.55} 0`} /><path d={`M${s * 0.2} ${s} V${s * 0.55} A${s * 0.35} ${s * 0.35} 0 0 1 ${s * 0.55} ${s * 0.2} H${s}`} /><circle cx={s * 0.3} cy={s * 0.3} r={sw * 2} fill={c} /></g>) },
  { id: 'sao', label: 'Sao trong ô', draw: (s, c, sw) => (<g><rect x={0} y={0} width={s * 0.42} height={s * 0.42} fill="#fff" stroke={c} strokeWidth={sw} /><polygon points={star(s * 0.21, s * 0.21, s * 0.17, s * 0.07)} fill={c} /></g>) },
  { id: 'la', label: 'Cành lá', draw: (s, c, sw) => (<g fill={c}><path d={`M${s * 0.05} ${s * 0.05} Q${s * 0.6} ${s * 0.1} ${s * 0.95} ${s * 0.05}`} fill="none" stroke={c} strokeWidth={sw} /><path d={`M${s * 0.05} ${s * 0.05} Q${s * 0.1} ${s * 0.6} ${s * 0.05} ${s * 0.95}`} fill="none" stroke={c} strokeWidth={sw} />{[0.3, 0.55, 0.8].map((k) => <ellipse key={'a' + k} cx={s * k} cy={s * 0.14} rx={s * 0.09} ry={s * 0.04} transform={`rotate(25 ${s * k} ${s * 0.14})`} />)}{[0.3, 0.55, 0.8].map((k) => <ellipse key={'b' + k} cx={s * 0.14} cy={s * k} rx={s * 0.04} ry={s * 0.09} transform={`rotate(-25 ${s * 0.14} ${s * k})`} />)}</g>) },
  { id: 'tamgiac', label: 'Tam giác', draw: (s, c) => <polygon points={`0,0 ${s * 0.45},0 0,${s * 0.45}`} fill={c} /> },
];

/* ---------- Khung mẫu ---------- */
const mk = (p: Partial<PageBorder>): PageBorder => ({ ...NO_BORDER, setting: 'box', ...p });
const art = (name: string, id: string, artWidth = 14, o: Partial<PageBorder> = {}) => ({ name, b: mk({ art: id, artWidth, ...o }) });
export const FRAME_PRESETS: { name: string; b: PageBorder }[] = [
  { name: 'Hành chính – nét đôi', b: mk({ line: 'double', color: '#000000', width: 0.75 }) },
  { name: 'Luận văn – đậm ngoài mảnh trong', b: mk({ line: 'thickThinM', color: '#000000', width: 1.5 }) },
  { name: 'Báo cáo – mảnh ngoài đậm trong', b: mk({ line: 'thinThickM', color: '#000000', width: 1.5 }) },
  { name: 'Mảnh – đậm – mảnh', b: mk({ line: 'thinThickThinS', color: '#000000', width: 1.5 }) },
  { name: 'Giấy khen – hoa văn góc', b: mk({ line: 'double', color: '#b45309', width: 1, corner: 'hoavan' }) },
  { name: 'Trang trọng – góc vuông kép', b: mk({ line: 'single', color: '#000000', width: 1, corner: 'vuongkep' }) },
  { name: 'Góc lượn tròn', b: mk({ line: 'thinThickS', color: '#000000', width: 1, corner: 'luon' }) },
  { name: 'Trống đồng', b: mk({ art: 'trongdong', color: '#92400e', artWidth: 14 }) },
  { name: 'Hoa sen', b: mk({ art: 'sen', color: '#db2777', artWidth: 14 }) },
  { name: 'Hoa mai ngày Tết', b: mk({ art: 'hoamai', artWidth: 15 }) },
  { name: 'Hồi văn', b: mk({ art: 'meander', color: '#7c2d12', artWidth: 12 }) },
  { name: 'Sóng nước', b: mk({ art: 'song', color: '#0369a1', artWidth: 14 }) },
  { name: 'Lá xanh', b: mk({ art: 'la', color: '#15803d', artWidth: 13 }) },
  { name: 'Gợn sóng', b: mk({ line: 'wave', color: '#000000', width: 1.5 }) },
  { name: 'Bóng đổ', b: mk({ setting: 'shadow', line: 'single', color: '#000000', width: 1.5 }) },
  { name: 'Nổi 3-D', b: mk({ setting: '3d', line: 'emboss3d', color: '#000000', width: 2.25 }) },
  { name: 'Hiện đại – cạnh trái', b: mk({ setting: 'custom', line: 'single', color: '#9D174D', width: 6, sides: { t: false, r: false, b: false, l: true } }) },
  { name: 'Đầu – cuối trang', b: mk({ setting: 'custom', line: 'thickThinS', color: '#000000', width: 1.5, sides: { t: true, r: false, b: true, l: false } }) },
  { name: 'Nét đơn mảnh', b: mk({ line: 'single', width: 0.75 }) },
  { name: 'Nét đơn đậm', b: mk({ line: 'single', width: 3 }) },
  { name: 'Hồ sơ – nét ba', b: mk({ line: 'triple', width: 0.75 }) },
  { name: 'Mảnh ngoài, đậm trong (hở lớn)', b: mk({ line: 'thinThickL', width: 3 }) },
  { name: 'Đậm ngoài, mảnh trong (hở lớn)', b: mk({ line: 'thickThinL', width: 3 }) },
  { name: 'Khung chấm', b: mk({ line: 'dotted', width: 2.25 }) },
  { name: 'Khung gạch', b: mk({ line: 'dashed', width: 1.5 }) },
  { name: 'Gợn sóng đôi', b: mk({ line: 'doubleWave', width: 0.75 }) },
  { name: 'Hồ sơ thầu – đôi, hoa văn góc', b: mk({ line: 'thickThinM', width: 1.5, corner: 'hoavan' }) },
  { name: 'Bìa – cành lá góc', b: mk({ line: 'double', width: 0.75, corner: 'la' }) },
  { name: 'Bằng khen – sao góc', b: mk({ line: 'thinThickThinM', width: 1.5, corner: 'sao', color: '#C00000' }) },
  { name: 'Kẻ trên và dưới', b: mk({ setting: 'custom', line: 'double', width: 0.75, sides: { t: true, r: false, b: true, l: false } }) },
  art('Sao đặc', 'starsBlack'), art('Sao có bóng', 'starsShadowed'), art('Bàn cờ', 'checkered', 12), art('Hình thoi đôi', 'doubleDiamonds'), art('Vòm vỏ sò', 'archedScallops', 15),
  art('Dây xoắn', 'twistedLines1', 12), art('Nút bện', 'celticKnotwork', 15), art('Thổ cẩm', 'southwest', 15), art('Hoa văn bộ lạc', 'tribal1', 15), art('Dây leo', 'vine', 14, { color: '#2E7D32' }),
  art('Hoa in khối', 'flowersBlockPrint', 14, { color: '#AD1457' }), art('Hoa cúc', 'flowersDaisies', 16), art('Hoa hồng', 'flowersRedRose', 16), art('Lá phong', 'mapleLeaf', 16), art('Bông tuyết', 'snowflakes', 15, { color: '#0277BD' }),
  art('Cây thông', 'christmasTree', 17), art('Quà tặng', 'packages', 16), art('Bóng bay', 'balloons3Colors', 17), art('Pháo tết', 'firecrackers', 17), art('Trái tim', 'hearts', 14), art('Quả táo – học đường', 'apples', 16), art('Bút chì', 'pencils', 16), art('Nốt nhạc', 'musicNotes', 15),
];

/* ---------- Vẽ ---------- */
/** Họa tiết Word chỉ gồm các vạch thẳng: [vị trí, bề dày] theo phần của bề rộng dải (w:sz pt), từ mép ngoài vào trong – đo trên bản in PDF */
const ART_BANDS: Record<string, [number, number][]> = { basicWideInline: [[0, 0.06], [0.39, 0.61]], basicWideOutline: [[0, 0.61], [0.94, 0.06]] };
const frameStrokes = (b: PageBorder, k: number): { list: Stroke[]; total: number } => {
  const band = b.wordArt && b.wordArt.sig === artSig(b) ? ART_BANDS[b.wordArt.val] : undefined;
  if (!band) return strokesFor(b.line, b.width * k, k);
  const T = b.wordArt!.sz * PT * k;
  return { list: band.map(([d, w]) => ({ d: (d + w / 2) * T, w: Math.max(0.35, w * T), cap: 'square' as const })), total: T };
};
export function FrameSvg(p: { b: PageBorder; w: number; h: number; margins: { t: number; r: number; b: number; l: number }; scale?: number }) {
  const { b, w: W, h: H } = p;
  if (b.setting === 'none') return null;
  const k = p.scale ?? 1; // dùng cho hình thu nhỏ
  const off = (sd: 't' | 'r' | 'b' | 'l') => (b.offsets ? b.offsets[sd] : b.offset) * PT * k;
  const sides = b.setting === 'custom' ? b.sides : { t: true, r: true, b: true, l: true };
  // bề dày khung: đo từ chữ thì khoảng cách tính tới mép TRONG của khung (như Word), đo từ mép giấy tính tới mép ngoài
  const thick = b.art ? Math.max(6, b.artWidth * PT * k) : frameStrokes(b, k).total;
  const ins =
    b.measure === 'edge'
      ? { t: off('t'), r: off('r'), b: off('b'), l: off('l') }
      : { t: p.margins.t - off('t') - thick, r: p.margins.r - off('r') - thick, b: p.margins.b - off('b') - thick, l: p.margins.l - off('l') - thick };
  const out: ReactNode[] = [];
  const x0 = ins.l, y0 = ins.t, x1 = W - ins.r, y1 = H - ins.b;
  const col = b.color;

  if (b.art) {
    const art = ARTS.find((a) => a.id === b.art);
    if (art) {
      const s = Math.max(6, b.artWidth * PT * k);
      const along = (len: number) => Math.max(1, Math.round(len / s));
      const place = (side: 't' | 'r' | 'b' | 'l') => {
        const horiz = side === 't' || side === 'b';
        const len = horiz ? x1 - x0 - 2 * s : y1 - y0 - 2 * s;
        const n = along(len);
        const step = len / n;
        const rot = art.up ? 0 : { t: 0, r: 90, b: 180, l: 270 }[side];
        for (let i = 0; i < n; i++) {
          const cx = horiz ? x0 + s + step * (i + 0.5) : side === 'r' ? x1 - s / 2 : x0 + s / 2;
          const cy = horiz ? (side === 't' ? y0 + s / 2 : y1 - s / 2) : y0 + s + step * (i + 0.5);
          out.push(<g key={`${side}${i}`} transform={`translate(${cx - s / 2} ${cy - s / 2}) rotate(${rot} ${s / 2} ${s / 2})`}>{art.draw(s, col)}</g>);
        }
      };
      (['t', 'r', 'b', 'l'] as const).forEach((sd) => sides[sd] && place(sd));
      // góc
      ([[x0, y0, 0], [x1 - s, y0, 90], [x1 - s, y1 - s, 180], [x0, y1 - s, 270]] as const).forEach(([x, y, r], i) =>
        out.push(<g key={'c' + i} transform={`translate(${x} ${y}) rotate(${art.up ? 0 : r} ${s / 2} ${s / 2})`}>{art.draw(s, col)}</g>),
      );
    }
  } else {
    const { list, total } = frameStrokes(b, k);
    const light = shade(col, 0.55), dark = shade(col, -0.35);
    list.forEach((st, i) => {
      const toneCol = (side: 't' | 'r' | 'b' | 'l') => {
        if (st.tone === 'light') return light;
        if (st.tone === 'dark') return dark;
        if (st.tone === 'outer') return side === 't' || side === 'l' ? light : dark;
        if (st.tone === 'inner') return side === 't' || side === 'l' ? dark : light;
        if (b.setting === '3d') return side === 't' || side === 'l' ? light : dark;
        return col;
      };
      const d = st.d;
      const seg = {
        t: [x0 + d, y0 + d, x1 - d, y0 + d],
        r: [x1 - d, y0 + d, x1 - d, y1 - d],
        b: [x0 + d, y1 - d, x1 - d, y1 - d],
        l: [x0 + d, y0 + d, x0 + d, y1 - d],
      } as const;
      (['t', 'r', 'b', 'l'] as const).forEach((sd) => {
        if (!sides[sd]) return;
        const [ax, ay, bx, by] = seg[sd];
        if (st.wave) {
          const amp = Math.max(1.5, b.width * PT * k * 1.2);
          const horiz = ay === by;
          const len = horiz ? bx - ax : by - ay;
          const n = Math.max(2, Math.round(len / (amp * 4)));
          const step = len / n;
          let dd = `M${ax} ${ay}`;
          for (let j = 0; j < n; j++) {
            const sgn = j % 2 ? 1 : -1;
            dd += horiz ? ` q${step / 2} ${sgn * amp * 2} ${step} 0` : ` q${sgn * amp * 2} ${step / 2} 0 ${step}`;
          }
          out.push(<path key={`${i}${sd}`} d={dd} fill="none" stroke={toneCol(sd)} strokeWidth={st.w} />);
        } else {
          out.push(<line key={`${i}${sd}`} x1={ax} y1={ay} x2={bx} y2={by} stroke={toneCol(sd)} strokeWidth={st.w} shapeRendering={st.dash ? undefined : 'crispEdges'} strokeDasharray={st.dash} strokeLinecap={st.cap ?? 'square'} />);
        }
      });
    });
    if (b.setting === 'shadow') {
      const sw = Math.max(3, b.width * PT * k * 2.5);
      out.push(<rect key="shr" x={x1} y={y0 + sw} width={sw} height={y1 - y0} fill={col} />);
      out.push(<rect key="shb" x={x0 + sw} y={y1} width={x1 - x0} height={sw} fill={col} />);
    }
    void total;
  }
  if (b.corner) {
    const cd = CORNERS.find((c) => c.id === b.corner);
    if (cd) {
      const s = (28 + b.width * 6) * k;
      const sw = Math.max(0.8, b.width * PT * k * 0.9);
      const inset = 3 * k;
      ([[x0 + inset, y0 + inset, 0], [x1 - inset, y0 + inset, 90], [x1 - inset, y1 - inset, 180], [x0 + inset, y1 - inset, 270]] as const).forEach(([x, y, r], i) =>
        out.push(<g key={'k' + i} transform={`translate(${x} ${y}) rotate(${r})`}>{cd.draw(s, b.color, sw)}</g>),
      );
    }
  }
  return (
    <svg className="frame-svg" width={W} height={H} viewBox={`0 0 ${W} ${H}`} aria-hidden>
      {out}
    </svg>
  );
}

/** Khung vẽ theo kích thước thật của phần tử cha */
export function PageFrame(p: { b: PageBorder; margins: { t: number; r: number; b: number; l: number } }) {
  const ref = useRef<HTMLDivElement>(null);
  const [sz, setSz] = useState<[number, number]>([0, 0]);
  useEffect(() => {
    const el = ref.current?.parentElement;
    if (!el) return;
    const ro = new ResizeObserver(() => setSz([el.offsetWidth, el.offsetHeight]));
    ro.observe(el);
    setSz([el.offsetWidth, el.offsetHeight]);
    return () => ro.disconnect();
  }, []);
  return (
    <div ref={ref} className="page-frame-layer">
      {sz[0] > 0 && <FrameSvg b={p.b} w={sz[0]} h={sz[1]} margins={p.margins} />}
    </div>
  );
}

/** Hình thu nhỏ trang có khung (dùng cho thư viện mẫu và xem trước) */
export function FrameThumb(p: { b: PageBorder; w?: number; h?: number; lines?: boolean }) {
  const w = p.w ?? 74, h = p.h ?? 100;
  const scale = w / 794; // trang A4 rộng ~794px
  const m = { t: 76 * scale * 1.0, r: 57 * scale, b: 76 * scale, l: 113 * scale };
  return (
    <span className="frame-thumb" style={{ width: w, height: h }}>
      <FrameSvg b={{ ...p.b, offset: p.b.offset }} w={w} h={h} margins={m} scale={scale * 1.6} />
      {p.lines !== false && (
        <svg className="thumb-lines" width={w} height={h}>
          {Array.from({ length: 6 }, (_, i) => <rect key={i} x={w * 0.28} y={h * 0.3 + i * h * 0.08} width={w * (i % 3 === 2 ? 0.3 : 0.44)} height={1.5} fill="#cbd5e1" />)}
        </svg>
      )}
    </span>
  );
}

function LineSample({ style, color, width }: { style: LineStyle; color: string; width: number }) {
  const W = 150;
  const { list } = strokesFor(style, width);
  const H = 22;
  return (
    <svg width={W} height={H}>
      {list.map((st, i) => {
        const y = Math.min(H - 2, 4 + st.d);
        const c = st.tone === 'light' || st.tone === 'outer' ? shade(color, 0.55) : st.tone === 'dark' || st.tone === 'inner' ? shade(color, -0.35) : color;
        if (st.wave) {
          let d = `M4 ${y}`;
          for (let j = 0; j < 14; j++) d += ` q5 ${j % 2 ? 4 : -4} 10 0`;
          return <path key={i} d={d} fill="none" stroke={c} strokeWidth={st.w} />;
        }
        return <line key={i} x1={4} x2={W - 4} y1={y} y2={y} stroke={c} strokeWidth={st.w} strokeDasharray={st.dash} strokeLinecap={st.cap ?? 'butt'} />;
      })}
    </svg>
  );
}

/** cover, body: trang bìa / phần nội dung; sec, first, notFirst: section chứa con trỏ (mọi trang / chỉ trang đầu / trừ trang đầu) */
export type BorderScope = 'all' | 'cover' | 'body' | 'sec' | 'first' | 'notFirst';

/* ---------- Hộp thoại Viền và tô nền ---------- */
export type BorderTab = 'obj' | 'border' | 'gallery' | 'shade';
/** obj: bảng, ô, đoạn văn đang chọn (thẻ Viền, Tô nền); chỉ phần người dùng đổi mới được áp */
export function BorderDialog(p: { value: PageBorder; scope: BorderScope; hasCover: boolean; tab: BorderTab; obj: ObjCtx | null; onClose: () => void; onApply: (page: { b: PageBorder; scope: BorderScope } | null, obj: ObjState | null) => void }) {
  const [b, setB0] = useState<PageBorder>(p.value);
  const [scope, setScope0] = useState<BorderScope>(p.scope);
  const [tab, setTab] = useState<BorderTab>(p.obj ? p.tab : p.tab === 'gallery' ? 'gallery' : 'border');
  const [obj, setObj] = useState<ObjState | null>(() => (p.obj ? initObj(p.obj) : null));
  const dirty = useRef({ page: false, obj: false });
  const setB: typeof setB0 = (v) => { dirty.current.page = true; setB0(v); };
  const setScope = (v: BorderScope) => { dirty.current.page = true; setScope0(v); };
  const putObj = (v: ObjState) => { dirty.current.obj = true; setObj(v); };
  const set = (patch: Partial<PageBorder>) => setB((x) => ({ ...x, ...patch, setting: patch.setting ?? (x.setting === 'none' ? 'box' : x.setting) }));
  const settings: [Setting, string][] = [['none', 'Không'], ['box', 'Hộp'], ['shadow', 'Bóng'], ['3d', '3-D'], ['custom', 'Tùy chỉnh']];
  const toggleSide = (s: 't' | 'r' | 'b' | 'l') => setB((x) => ({ ...x, setting: 'custom', sides: { ...x.sides, [s]: x.setting === 'none' || !x.sides[s] } }));
  const tabs: [BorderTab, string][] = [...(p.obj ? [['obj', 'Viền'] as [BorderTab, string]] : []), ['border', 'Viền trang'], ['gallery', 'Khung mẫu'], ...(p.obj ? [['shade', 'Tô nền'] as [BorderTab, string]] : [])];
  return (
    <Dialog
      title="Viền và tô nền"
      onClose={p.onClose}
      width={760}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(dirty.current.page ? { b, scope } : null, dirty.current.obj ? obj : null)}>OK</button></>}
    >
      <div className="seg" role="tablist">
        {tabs.map(([k, l]) => <button key={k} type="button" role="tab" aria-selected={tab === k} className={tab === k ? 'on' : ''} onClick={() => setTab(k)}>{l}</button>)}
      </div>
      {tab === 'obj' && p.obj && obj ? <ObjBorderPane c={p.obj} s={obj} set={putObj} /> : tab === 'shade' && p.obj && obj ? <ObjShadePane c={p.obj} s={obj} set={putObj} /> : tab === 'gallery' ? (
        <div className="frame-gallery">
          {FRAME_PRESETS.map((f) => (
            <button key={f.name} className={JSON.stringify(f.b) === JSON.stringify(b) ? 'on' : ''} onClick={() => { setB(f.b); }}>
              <FrameThumb b={f.b} />
              <span>{f.name}</span>
            </button>
          ))}
        </div>
      ) : (
        <div className="bd-grid">
          <div className="bd-col">
            <div className="bd-lab">Thiết lập</div>
            {settings.map(([v, l]) => (
              <button key={v} className={'bd-set' + (b.setting === v ? ' on' : '')} onClick={() => setB((x) => ({ ...x, setting: v, sides: v === 'custom' ? x.sides : { t: true, r: true, b: true, l: true } }))}>
                <FrameThumb b={v === 'none' ? NO_BORDER : { ...NO_BORDER, setting: v, line: v === '3d' ? 'emboss3d' : 'single', color: '#475569', width: 1.5 }} w={30} h={38} lines={false} />
                {l}
              </button>
            ))}
          </div>
          <div className="bd-col mid">
            <div className="bd-lab">Kiểu nét</div>
            <div className="bd-styles">
              {LINE_STYLES.map((s) => (
                <button key={s.id} title={s.label} className={!b.art && b.line === s.id ? 'on' : ''} onClick={() => set({ line: s.id, art: null })}>
                  <LineSample style={s.id} color={b.color} width={Math.min(b.width, 3)} />
                </button>
              ))}
            </div>
            <div className="bd-row">
              <label className="field">Màu<ColorField label="Màu viền" value={b.color} onChange={(c) => set({ color: c })} /></label>
            </div>
            <div className="bd-lab">Độ dày</div>
            <div className="bd-widths" role="radiogroup" aria-label="Độ dày">
              {WIDTHS.map((w) => (
                <button key={w} type="button" title={`${w.toLocaleString('vi-VN')} pt`} className={b.width === w ? 'on' : ''} onClick={() => set({ width: w })}>
                  <svg width={30} height={10} aria-hidden><line x1={2} x2={28} y1={5} y2={5} stroke={b.color} strokeWidth={Math.max(0.6, w * 1.333)} /></svg>
                  <span>{w.toLocaleString('vi-VN')}</span>
                </button>
              ))}
            </div>
            <div className="bd-lab">Viền họa tiết</div>
            <div className="bd-arts" role="radiogroup" aria-label="Viền họa tiết">
              <button type="button" title="Không dùng họa tiết" className={!b.art ? 'on' : ''} onClick={() => set({ art: null })}><span className="bd-none">Không</span></button>
              {ARTS.map((a) => (
                <button key={a.id} type="button" title={a.label} aria-label={a.label} className={b.art === a.id ? 'on' : ''} onClick={() => set({ art: a.id })}>
                  <svg width={58} height={18} viewBox="0 0 58 18" aria-hidden>{[0, 1, 2].map((k) => <g key={k} transform={`translate(${1 + k * 19} 1)`}>{a.draw(16, b.color)}</g>)}</svg>
                </button>
              ))}
            </div>
            {b.art && (
              <label className="field inline">Cỡ họa tiết
                <input type="number" min={6} max={31} value={b.artWidth} onChange={(e) => set({ artWidth: +e.target.value })} style={{ width: 70 }} /> pt
              </label>
            )}
            <div className="bd-lab">Họa tiết ở góc</div>
            <div className="bd-corners" role="radiogroup" aria-label="Họa tiết ở góc">
              <button type="button" title="Không có họa tiết góc" className={!b.corner ? 'on' : ''} onClick={() => set({ corner: null })}><span className="bd-none">Không</span></button>
              {CORNERS.map((c) => (
                <button key={c.id} type="button" title={c.label} aria-label={c.label} className={b.corner === c.id ? 'on' : ''} onClick={() => set({ corner: c.id })}>
                  <svg width={34} height={34} viewBox="0 0 34 34" aria-hidden>
                    <path d="M3 33V3h30" fill="none" stroke="#cbd5e1" strokeWidth={1} />
                    <g transform="translate(5 5)">{c.draw(22, b.color, 1.2)}</g>
                  </svg>
                </button>
              ))}
            </div>
          </div>
          <div className="bd-col">
            <div className="bd-lab">Xem trước</div>
            <div className="muted small">Bấm vào sơ đồ hoặc dùng các nút để bật/tắt từng cạnh.</div>
            <div className="bd-prev">
              <button className="side t" onClick={() => toggleSide('t')} title="Cạnh trên">▔</button>
              <button className="side l" onClick={() => toggleSide('l')} title="Cạnh trái">▏</button>
              <FrameThumb b={b} w={150} h={200} />
              <button className="side r" onClick={() => toggleSide('r')} title="Cạnh phải">▕</button>
              <button className="side b" onClick={() => toggleSide('b')} title="Cạnh dưới">▁</button>
            </div>
            <label className="field">Áp dụng cho
              <select value={scope} onChange={(e) => setScope(e.target.value as BorderScope)}>
                <option value="all">Toàn bộ tài liệu</option>
                <option value="sec">Section này</option>
                <option value="first">Section này – Chỉ trang đầu</option>
                <option value="notFirst">Section này – Trừ trang đầu</option>
                {p.hasCover && <option value="cover">Trang bìa</option>}
                {p.hasCover && <option value="body">Nội dung (mọi trang trừ trang bìa)</option>}
              </select>
            </label>
              <div className="bd-opts">
                <label className="field">Đo từ
                  <select value={b.measure} onChange={(e) => setB({ ...b, measure: e.target.value as PageBorder['measure'], offset: e.target.value === 'edge' ? 24 : 4, offsets: undefined })}>
                    <option value="edge">Mép giấy</option>
                    <option value="text">Chữ (lề)</option>
                  </select>
                </label>
                <label className="field">Khoảng cách (pt)<input type="number" min={0} max={31} value={b.offset} onChange={(e) => setB({ ...b, offset: +e.target.value, offsets: undefined })} style={{ width: 70 }} /></label>
              </div>
          </div>
        </div>
      )}
    </Dialog>
  );
}
