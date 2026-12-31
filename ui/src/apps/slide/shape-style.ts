/* Kiểu của hình vẽ (tô, trong suốt, chuyển màu, viền, bóng) dùng chung cho Writer, Sheet, Slide. */
import type { GradFill } from '../sheet/model';
import { hx, parseColor, withAlpha } from '../../shell/color-alpha';
import { fillColor, shadowCss, type Fill, type Line } from './dml';
import type { Shape } from './model';
import type { LibShape } from './shape-lib';

/** pha với trắng (k > 0) hoặc đen (k < 0) */
export const mix = (c: string, k: number) => { const p = parseColor(c), t = k > 0 ? 255 : 0, q = Math.abs(k); return `#${hx(p.r + (t - p.r) * q)}${hx(p.g + (t - p.g) * q)}${hx(p.b + (t - p.b) * q)}`; };

/** độ trong suốt của phần tô (0–100 %) */
export function transparency(f?: Fill): number {
  const c = f?.kind === 'solid' ? f.c : f?.kind === 'grad' ? f.stops[0]?.[1] : undefined;
  return c ? Math.round((1 - parseColor(c).a) * 100) : 0;
}
export const gradToFill = (g: GradFill): Fill => (g.box ? { kind: 'grad', stops: g.st, ang: 0, path: 'circle' } : { kind: 'grad', stops: g.st, ang: g.deg ?? 0 });
export const fillToGrad = (f?: Fill): GradFill | undefined => (f?.kind !== 'grad' ? undefined : { st: f.stops.map(([p, c]) => [p, withAlpha(c, 1)]), ...(f.path ? { box: [0.5, 0.5, 0.5, 0.5] as [number, number, number, number] } : { deg: Math.round(f.ang) }) });
/** các mẫu chuyển màu dựng từ màu tô đang có */
export function gradPresets(base: string): [string, GradFill][] {
  const c = base || '#4472C4', l = mix(c, 0.75), d = mix(c, -0.4);
  return [
    ['Nhạt ở trên, đậm ở dưới', { deg: 90, st: [[0, l], [1, c]] }], ['Đậm ở trên, nhạt ở dưới', { deg: 270, st: [[0, l], [1, c]] }],
    ['Nhạt bên trái, đậm bên phải', { deg: 0, st: [[0, l], [1, c]] }], ['Chéo từ góc trên trái', { deg: 45, st: [[0, l], [1, c]] }],
    ['Tối dần xuống dưới', { deg: 90, st: [[0, c], [1, d]] }], ['Sáng ở giữa', { box: [0.5, 0.5, 0.5, 0.5], st: [[0, l], [1, c]] }],
  ];
}

/** đổi độ trong suốt (0–100 %) của màu tô */
export function fillAlpha(f: Fill | undefined, pct: number): Fill | undefined {
  const a = 1 - pct / 100;
  return f?.kind === 'solid' ? { ...f, c: withAlpha(f.c, a) } : f?.kind === 'grad' ? { ...f, stops: f.stops.map(([p, c]) => [p, withAlpha(c, a)]) } : f;
}
/** đổi màu tô, giữ độ trong suốt đang có; c rỗng = không tô */
export const fillWith = (f: Fill | undefined, c: string): Fill => (c ? { kind: 'solid', c: withAlpha(c, 1 - transparency(f) / 100) } : { kind: 'none' });
export const gradWith = (f: Fill | undefined, g: GradFill): Fill => { const t = transparency(f), n = gradToFill(g); return t ? fillAlpha(n, t)! : n; };
/** màu đại diện để dựng mẫu chuyển màu, bảng chọn màu */
export const baseColor = (f?: Fill): string => (f?.kind === 'solid' ? withAlpha(f.c, 1) : f?.kind === 'grad' ? withAlpha(f.stops[f.stops.length - 1][1], 1) : '');
/** chữ trắng trên nền đậm, đen trên nền nhạt hoặc không nền */
export function inkOn(f?: Fill): string {
  const c = baseColor(f); if (!c || transparency(f) > 60) return '#000000';
  const p = parseColor(c); return p.r * 0.299 + p.g * 0.587 + p.b * 0.114 < 150 ? '#FFFFFF' : '#000000';
}
/** nét đứt: tên trong tệp → [tên hiện, tỉ lệ theo bề dày nét] */
export const DASHES: [string, string, number[]][] = [['solid', 'Nét liền', []], ['sysDot', 'Chấm tròn', [1, 1]], ['sysDash', 'Gạch ngắn', [3, 1]], ['dash', 'Gạch', [4, 3]], ['dashDot', 'Gạch chấm', [4, 3, 1, 3]], ['lgDash', 'Gạch dài', [8, 3]]];
export const dashOf = (pd: string | undefined, w: number): string | undefined => { const d = DASHES.find((x) => x[0] === pd)?.[2]; return d?.length ? d.map((v) => +(v * w).toFixed(2)).join(' ') : undefined; };
/** vá đường viền: đổi độ dày thì nét đứt giãn theo */
export function lineWith(l: Line | null | undefined, p: Partial<Line>, w0 = 4 / 3): Line {
  const n: Line = { ...(l ?? { c: '#000000', w: w0 }), ...p };
  if (n.pd === 'solid') delete n.pd;
  if (n.pd && (p.pd || p.w)) n.dash = dashOf(n.pd, n.w) ?? n.dash; else if (!n.pd) delete n.dash;
  if (!n.head) delete n.head; if (!n.tail) delete n.tail;
  return n;
}
/** các mẫu bóng: lệch ngang, lệch dọc, độ nhòe (px), độ đậm */
export const SHADOWS: [string, number, number, number, number][] = [
  ['Dưới bên phải', 3, 3, 5, 0.4], ['Phía dưới', 0, 4, 5, 0.4], ['Dưới bên trái', -3, 3, 5, 0.4], ['Bên phải', 4, 0, 5, 0.4], ['Đều bốn phía', 0, 0, 9, 0.5], ['Bên trái', -4, 0, 5, 0.4], ['Phía trên', 0, -4, 5, 0.4],
  ['Rõ nét, không nhòe', 5, 5, 0, 0.35], ['Rộng và mềm', 6, 8, 18, 0.35],
];
export const shadowOfPreset = (s: (typeof SHADOWS)[number]) => shadowCss(s[1], s[2], s[3], `rgba(0, 0, 0, ${s[4]})`);

/* ---------- vá kiểu trên mô hình Shape (Slide, Sheet) ---------- */
export const fillNow = (sh: Shape): Fill | undefined => (sh.fillX && (fillColor(sh.fillX) ?? 'transparent') === (sh.fill || 'transparent') ? sh.fillX : !sh.fill || sh.fill === 'transparent' ? { kind: 'none' } : { kind: 'solid', c: sh.fill });
export const lineNow = (sh: Shape): Line | null => (sh.lineX !== undefined && (sh.lineX ? sh.lineX.c : 'transparent') === sh.stroke ? sh.lineX : sh.stroke && sh.stroke !== 'transparent' ? { c: sh.stroke, w: sh.lineX?.w ?? 2 } : null);
export const patchFill = (f: Fill): Partial<Shape> => ({ fillX: f, fill: fillColor(f) ?? 'transparent' });
export const patchLine = (l: Line | null): Partial<Shape> => ({ lineX: l, stroke: l ? l.c : 'transparent' });
/** đổi sang dạng hình khác, giữ chỗ, cỡ, màu và chữ */
export const patchPrst = (it: LibShape): Partial<Shape> => ({ prst: it.prst, adj: it.adj, path: undefined, kind: 'rect' });
