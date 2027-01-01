/* =====================================================================
   Đầu/chân trang thiết kế tự do (W169): đường kẻ và khung nhiều kiểu nét, dải màu, hình vẽ, bảng, chia cột.
   - Dữ liệu nằm trong HfDeco (hx, fx của HF) nên đi theo section, "Liên kết với trước", mẫu của tôi, Hoàn tác như các phần khác.
   - Hiển thị: mỗi nét là một khối màu/dải lặp căn theo điểm ảnh (không vẽ bằng viền CSS: viền không có nét ba, dày – mảnh, lượn sóng).
   - DOCX: bảng khung một hàng (tblCaption "P.Office") mang viền, nền, lề ô thật; bảng của người dùng là bảng lồng ở hàng hai; hình vẽ là
     wps neo theo trang giấy. Đọc lại từ chính các thuộc tính đó nên sửa bằng Word rồi mở lại vẫn đúng.
   ===================================================================== */
import { parseColor, withAlpha } from '../../shell/color-alpha';
import type { CSSProperties, ReactNode } from 'react';
import { inkOn, type HF, type HfDeco } from './docx-common';
import { custGeomXml } from '../slide/dml';
import type { ReadShape } from './wshape';

export type HfLineStyle = 'single' | 'double' | 'triple' | 'dash' | 'dot' | 'dashdot' | 'thickthin' | 'thinthick' | 'wave';
export type HfPos = 'near' | 'edge' | 'tb' | 'left' | 'right' | 'lr' | 'box';
/** s: kiểu nét, w: độ dày (pt), c: màu, p: vị trí */
export type HfLn = { s: HfLineStyle; w: number; c: string; p: HfPos };
/** Hình vẽ: tọa độ px đo từ góc trên trái trang giấy. line, arrow: điểm đầu (x, y), điểm cuối (x + w, y + h), w và h có thể âm.
    d: nét bút trong ô 1000×1000. b: nằm sau chữ */
export type HfShape = { k: 'line' | 'arrow' | 'rect' | 'round' | 'oval' | 'pen' | 'pic'; x: number; y: number; w: number; h: number; s: HfLineStyle; lw: number; c: string; f?: string; d?: string; rot?: number; b?: 1; /** độ đậm 0–1 (vắng = đậm đủ) */ o?: number; /** ảnh đặt tự do */ src?: string };
/** t: chữ trong ô (cùng cách ghi với ba ô của đầu trang), f: nền, d: kẻ chéo (1 xuống, 2 lên, 3 cả hai), a: căn */
export type HfCell = { t: string; f?: string; d?: number; a?: 'c' | 'r' };
export type HfTbl = { t: HfCell[][]; ws: number[]; ln: { s: HfLineStyle | 'none'; w: number; c: string } };
export type HfPen = { s: HfLineStyle; lw: number; c: string; f: string };
export type HfTool = 'sel' | HfShape['k'];

export const HF_LINES: [HfLineStyle, string][] = [['single', 'Nét đơn'], ['double', 'Nét đôi'], ['triple', 'Nét ba'], ['dash', 'Nét đứt'], ['dot', 'Nét chấm'], ['dashdot', 'Gạch chấm'], ['thickthin', 'Dày trên, mảnh dưới'], ['thinthick', 'Mảnh trên, dày dưới'], ['wave', 'Lượn sóng']];
export const HF_POS: [HfPos, string][] = [['near', 'Một nét sát thân trang'], ['edge', 'Một nét phía mép giấy'], ['tb', 'Trên và dưới'], ['left', 'Bên trái'], ['right', 'Bên phải'], ['lr', 'Hai bên'], ['box', 'Khung chữ nhật']];
export const HF_WIDTHS = [0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];
/** kiểu nét ↔ w:val. Tên nét dày – mảnh của Word tính từ dưới lên, từ phải sang (pgborders.ts flipPair) */
const TO_VAL: Record<HfLineStyle, string> = { single: 'single', double: 'double', triple: 'triple', dash: 'dashed', dot: 'dotted', dashdot: 'dotDash', thickthin: 'thinThickSmallGap', thinthick: 'thickThinSmallGap', wave: 'wave' };
export const styleOfVal = (v: string): HfLineStyle => (/^thinThick(?!Thin)/.test(v) ? 'thickthin' : /^thickThin(?!Thick)/.test(v) ? 'thinthick' : v === 'double' ? 'double' : /^triple|thinThickThin/.test(v) ? 'triple' : v === 'dashed' || v === 'dashSmallGap' ? 'dash' : v === 'dotted' ? 'dot' : /^dotDash|^dotDotDash/.test(v) ? 'dashdot' : /ave$/.test(v) ? 'wave' : 'single');
const flip = (s: HfLineStyle): HfLineStyle => (s === 'thickthin' ? 'thinthick' : s === 'thinthick' ? 'thickthin' : s);

const PX = 96 / 72, r2 = (n: number) => Math.round(n * 100) / 100;
export const sidesOf = (p: HfPos, hdr: boolean) => ({ t: p === 'tb' || p === 'box' || (hdr ? p === 'edge' : p === 'near'), b: p === 'tb' || p === 'box' || (hdr ? p === 'near' : p === 'edge'), l: p === 'left' || p === 'lr' || p === 'box', r: p === 'right' || p === 'lr' || p === 'box' });
/** Chừa quanh chữ: dọc (pt) theo Cỡ dải, ngang 4,5 pt khi có dải màu hoặc nét đứng */
export const padOf = (x: HfDeco): number => x.pad ?? (x.fill ? 2 : x.ln && x.ln.p !== 'near' ? 3 : x.ln ? 1 : 0);
export const HPAD = 4.5;
export const insetOf = (x: HfDeco): number => (x.wide && x.fill ? 0 : x.fill || (x.ln && /left|right|lr|box/.test(x.ln.p)) ? HPAD : 0);

/** các nét song song của một đường, tính từ trên xuống (từ trái sang): o = lệch, w = dày (px nguyên) */
function strokes(s: HfLineStyle, pt: number): { list: { o: number; w: number }[]; total: number } {
  const W = Math.max(1, Math.round(pt * PX)), pile = (...a: number[]) => { let o = 0; const list: { o: number; w: number }[] = []; a.forEach((v, i) => { if (!(i % 2)) list.push({ o, w: v }); o += v; }); return { list, total: o }; };
  return s === 'double' ? pile(W, W, W) : s === 'triple' ? pile(W, W, W, W, W) : s === 'thickthin' ? pile(W, 1, 1) : s === 'thinthick' ? pile(1, 1, W) : pile(s === 'wave' ? W + 4 : W);
}
function paint(s: HfLineStyle, w: number, c: string, vert: boolean): CSSProperties {
  const dir = vert ? '180deg' : '90deg', rep = (...a: number[]) => { let o = 0; const st = a.map((v, i) => { const k = i % 2 ? 'transparent' : c, x = `${k} ${o}px ${o + v}px`; o += v; return x; }); return { backgroundImage: `repeating-linear-gradient(${dir}, ${st.join(', ')})` }; };
  if (s === 'dash') return rep(w * 4 + 2, w * 2 + 2);
  if (s === 'dashdot') return rep(w * 4 + 3, w * 2 + 2, w, w * 2 + 2);
  if (s === 'dot') return w < 3 ? rep(w, w + 1) : { backgroundImage: `radial-gradient(circle, ${c} ${w / 2 - 0.4}px, transparent ${w / 2}px)`, backgroundSize: vert ? `${w}px ${w * 2}px` : `${w * 2}px ${w}px` };
  if (s === 'wave') {
    const k = w - 4, m = w / 2, a = k / 2, p = `M0 ${m}Q2 ${a - m + a} 4 ${m}T8 ${m}`, inner = `<path d="${p}" fill="none" stroke="${c}" stroke-width="${k}" stroke-linecap="square"/>`;
    const svg = vert ? `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="8"><g transform="matrix(0 1 1 0 0 0)">${inner}</g></svg>` : `<svg xmlns="http://www.w3.org/2000/svg" width="8" height="${w}">${inner}</svg>`;
    return { backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(svg)}")`, backgroundSize: vert ? `${w}px 8px` : `8px ${w}px` };
  }
  return { background: c };
}
const n6 = (c: string) => { const n = parseInt(c.slice(1), 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255]; };
/** màu c pha nhạt còn a trên nền bg (giấy trắng): Word không có độ trong suốt cho viền, nền ô nên ghi màu đã pha */
export const mixOn = (c: string, a: number | undefined, bg = '#FFFFFF') => { if (a === undefined || a >= 0.999 || !/^#[0-9a-f]{6}$/i.test(c)) return c; const x = n6(c), y = n6(bg); return '#' + x.map((v, i) => Math.round(v * a + y[i] * (1 - a)).toString(16).padStart(2, '0')).join('').toUpperCase(); };
/** Thiết kế với màu đã pha theo độ đậm nhạt của dải màu (f), đường kẻ (l), bảng (b) – dùng để vẽ và để ghi tệp */
export const faded = (x: HfDeco): HfDeco => {
  const o = x.op; if (!o) return x;
  const fill = x.fill && mixOn(x.fill, o.f);
  return { ...x, ...(fill ? { fill } : {}), ...(x.ln ? { ln: { ...x.ln, c: mixOn(x.ln.c, o.l) } } : {}),
    ...(x.tb ? { tb: { ...x.tb, ln: { ...x.tb.ln, c: mixOn(x.tb.ln.c, o.b, fill) }, t: x.tb.t.map((r) => r.map((q) => (q.f ? { ...q, f: mixOn(q.f, o.b, fill) } : q))) } } : {}) };
};
/** Khung chừa chỗ (padding) của đầu/chân trang có thiết kế và lớp trang trí nằm sau chữ */
export function hfFrame(x0: HfDeco, hdr: boolean, ml: number, mr: number): { css: CSSProperties; dec: ReactNode } {
  const x = faded(x0);
  const ln = x.ln, sd = ln ? sidesOf(ln.p, hdr) : { t: false, b: false, l: false, r: false };
  const st = ln ? strokes(ln.s, ln.w) : { list: [], total: 0 }, T = st.total, pv = padOf(x) * PX, ph = insetOf(x) * PX, wide = !!(x.wide && x.fill);
  const css: CSSProperties = { padding: `${r2(pv + (sd.t ? T : 0))}px ${r2(ph + (sd.r && !wide ? T : 0))}px ${r2(pv + (sd.b ? T : 0))}px ${r2(ph + (sd.l && !wide ? T : 0))}px`, color: x.ink ?? (x.fill ? inkOn(x.fill) : undefined), background: 'none', border: 0, borderRadius: 0, isolation: 'isolate' };
  const box = ln?.p === 'box', out: ReactNode[] = [];
  // khung: nét dày – mảnh soi gương quanh khung (nét kể trước nằm ngoài), các nét song song gập góc lồng nhau
  if (ln) for (const side of ['t', 'b', 'l', 'r'] as const) if (sd[side]) st.list.forEach(({ o, w }, i) => {
    const far = side === 'b' || side === 'r', off = box || !far ? o : T - o - w, v = side === 'l' || side === 'r', pos = { t: 'top', b: 'bottom', l: 'left', r: 'right' }[side];
    out.push(<i key={side + i} className="hf-ln" data-side={side} style={{ ...paint(ln.s, w, ln.c, v), [pos]: off, ...(v ? { top: box ? o : 0, bottom: box ? o : 0, width: w } : { left: box ? o : 0, right: box ? o : 0, height: w }) }} />);
  });
  return { css, dec: x.fill || out.length ? <div className="hf-dec" aria-hidden="true" contentEditable={false} style={{ background: x.fill, ...(wide ? { left: -ml, right: -mr } : {}) }}>{out}</div> : null };
}

/* ---------- thiết kế đang có → dạng sửa được ---------- */
export type HfPartKey = 'hdr' | 'ftr';
/** Bản sửa được của phần: đường kẻ, dải màu cũ (kiểu 'line', 'band' hoặc đọc từ tệp Word) đổi sang dạng thiết kế */
export function designOf(h: HF, part: HfPartKey): HfDeco {
  const x = part === 'hdr' ? h.hx : h.fx, st = part === 'hdr' ? h.hs : h.fs;
  if (x?.v) return JSON.parse(JSON.stringify(x)) as HfDeco;
  const o: HfDeco = { v: 1, ...(x?.sh ? { sh: JSON.parse(JSON.stringify(x.sh)) } : {}) };
  if (x?.fill) { o.fill = x.fill; if (x.ink) o.ink = x.ink; } else if (st === 'band') { o.fill = '#3C81B5'; o.ink = '#FFFFFF'; }
  if (x?.bd) o.ln = { s: styleOfVal(x.bd[0]), w: x.bd[1] / 8, c: x.bd[3], p: 'near' }; else if (st === 'line') o.ln = { s: 'single', w: 0.75, c: '#000000', p: 'near' };
  return o;
}
/** kiểu trình bày (lớp CSS, chữ ký) ứng với thiết kế */
export const stOf = (x: HfDeco): HF['hs'] => (x.fill ? 'band' : x.ln ? 'line' : 'plain');
/** thiết kế không còn gì → bỏ hẳn, đầu trang trở lại dạng thường */
export const tidy = (x: HfDeco): HfDeco | undefined => {
  if (x.sh && !x.sh.length) delete x.sh;
  if (!x.fill) delete x.wide;
  if (x.op) { if (!x.fill) delete x.op.f; if (!x.ln) delete x.op.l; if (!x.tb) delete x.op.b; for (const k of ['f', 'l', 'b'] as const) if (x.op[k] === undefined || x.op[k]! >= 0.999) delete x.op[k]; if (!Object.keys(x.op).length) delete x.op; }
  if (x.v && !x.ln && !x.fill && !x.tb && !x.ink && (x.cols ?? 3) === 3) { delete x.v; delete x.pad; delete x.cols; }
  return Object.keys(x).length ? x : undefined;
};
export const inkFor = (fill: string) => { const n = parseInt(fill.slice(1), 16); return 0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255) < 140 ? '#FFFFFF' : '#000000'; };
export const HF_DESIGNS: { name: string; f: (accent: string) => HfDeco }[] = [
  { name: 'Nét đôi', f: () => ({ v: 1, ln: { s: 'double', w: 0.75, c: '#000000', p: 'near' } }) },
  { name: 'Khung chữ nhật', f: () => ({ v: 1, pad: 4, ln: { s: 'single', w: 1, c: '#000000', p: 'box' } }) },
  { name: 'Dải màu, chữ trắng', f: (a) => ({ v: 1, fill: a, ink: inkFor(a), pad: 4 }) },
  { name: 'Dải màu hết bề ngang trang', f: (a) => ({ v: 1, fill: a, ink: inkFor(a), pad: 8, wide: 1 }) },
  { name: 'Dải nhạt, kẻ dày và mảnh', f: (a) => ({ v: 1, fill: '#E8EEF4', ink: '#000000', pad: 4, ln: { s: 'thickthin', w: 3, c: a, p: 'near' } }) },
];

/* ---------- hình vẽ ---------- */
export const boxOf = (s: HfShape) => ({ x: Math.min(s.x, s.x + s.w), y: Math.min(s.y, s.y + s.h), w: Math.abs(s.w), h: Math.abs(s.h) });
const dashOf = (s: HfLineStyle, w: number) => (s === 'dash' ? `${w * 4 + 2} ${w * 2 + 2}` : s === 'dot' ? `${w} ${w + 1}` : s === 'dashdot' ? `${w * 4 + 3} ${w * 2 + 2} ${w} ${w * 2 + 2}` : undefined);
/** nét ghép: phần của bề dày chung [lệch tâm, dày] */
const comp = (s: HfLineStyle, W: number): { n: [number, number][]; T: number } => {
  if (s === 'double') return { T: W * 3, n: [[-W, W], [W, W]] };
  if (s === 'triple') return { T: W * 5, n: [[-2 * W, W], [0, W], [2 * W, W]] };
  if (s === 'thickthin' || s === 'thinthick') { const t = Math.max(1, W / 3), T = W + 2 * t, a: [number, number][] = [[-T / 2 + W / 2, W], [T / 2 - t / 2, t]]; return { T, n: s === 'thickthin' ? a : a.map(([o, w]) => [-o, w]) }; }
  return { T: W, n: [[0, W]] };
};
export const shapeTotal = (s: HfShape) => comp(s.s, Math.max(1, s.lw * PX)).T;
export function ShapeG({ s }: { s: HfShape }) {
  if (s.o !== undefined && s.o < 0.999) return <g opacity={s.o}><ShapeG s={{ ...s, o: undefined }} /></g>;
  if (s.k === 'pic') { const b = boxOf(s); return <image href={s.src} x={b.x} y={b.y} width={b.w} height={b.h} preserveAspectRatio="none" transform={s.rot ? `rotate(${s.rot} ${b.x + b.w / 2} ${b.y + b.h / 2})` : undefined} />; }
  const W = Math.max(1, s.lw * PX), c = comp(s.s, W), b = boxOf(s), dash = dashOf(s.s, W), base = { stroke: s.c, strokeDasharray: dash, fill: 'none' };
  const rot = s.rot ? `rotate(${s.rot} ${b.x + b.w / 2} ${b.y + b.h / 2})` : undefined;
  if (s.k === 'line' || s.k === 'arrow') {
    const L = Math.hypot(s.w, s.h) || 1; let nx = -s.h / L, ny = s.w / L; if (ny < 0 || (!ny && nx < 0)) { nx = -nx; ny = -ny; } // lệch dương = phía dưới (bên phải)
    const crisp = !s.w || !s.h ? 'crispEdges' : undefined, a = Math.atan2(s.h, s.w), q = 6 + c.T * 2, ex = s.x + s.w, ey = s.y + s.h;
    return <g transform={rot}>{c.n.map(([o, w], i) => <line key={i} {...base} strokeWidth={w} shapeRendering={crisp} x1={r2(s.x + nx * o)} y1={r2(s.y + ny * o)} x2={r2(ex + nx * o)} y2={r2(ey + ny * o)} />)}
      {s.k === 'arrow' && <path d={`M${r2(ex - q * Math.cos(a - 0.45))} ${r2(ey - q * Math.sin(a - 0.45))}L${r2(ex)} ${r2(ey)}L${r2(ex - q * Math.cos(a + 0.45))} ${r2(ey - q * Math.sin(a + 0.45))}`} fill="none" stroke={s.c} strokeWidth={Math.max(1, Math.min(W, c.T))} strokeLinecap="round" />}</g>;
  }
  if (s.k === 'pen') return <g transform={rot}><path d={penPath(s)} {...base} fill={s.f ?? 'none'} strokeWidth={W} strokeLinecap="round" strokeLinejoin="round" /></g>;
  const one = (o: number, w: number, f: string, i: number) => { const W1 = Math.max(0, b.w - 2 * o), H1 = Math.max(0, b.h - 2 * o), p = { ...base, fill: f, strokeWidth: w };
    return s.k === 'oval' ? <ellipse key={i} {...p} cx={b.x + b.w / 2} cy={b.y + b.h / 2} rx={W1 / 2} ry={H1 / 2} /> : <rect key={i} {...p} x={r2(b.x + o)} y={r2(b.y + o)} width={r2(W1)} height={r2(H1)} rx={s.k === 'round' ? r2(Math.max(0, Math.min(b.w, b.h) * 0.25 - o)) : 0} shapeRendering={s.k === 'rect' && !s.rot ? 'crispEdges' : undefined} />; };
  return <g transform={rot}>{s.f && c.n.length > 1 ? one(0, 0, s.f, 9) : null}{c.n.map(([o, w], i) => one(o, w, c.n.length > 1 ? 'none' : s.f ?? 'none', i))}</g>;
}
/** đường của nét bút theo px của trang (số trong d là ô 1000×1000) */
export const penPath = (s: HfShape) => { const b = boxOf(s); let i = 0; return (s.d ?? '').replace(/([A-Za-z])|(-?\d*\.?\d+)/g, (_m, c: string, n: string) => { if (c) { i = 0; return c; } return String(r2(i++ % 2 ? b.y + (+n / 1000) * b.h : b.x + (+n / 1000) * b.w)); }); };
/** các điểm vừa vẽ (px) → nét bút trơn */
export function penShape(p: [number, number][], pen: HfPen): HfShape {
  const xs = p.map((q) => q[0]), ys = p.map((q) => q[1]), x = Math.min(...xs), y = Math.min(...ys), w = Math.max(1, Math.max(...xs) - x), h = Math.max(1, Math.max(...ys) - y);
  const n = (q: [number, number]) => `${Math.round(((q[0] - x) / w) * 1000)} ${Math.round(((q[1] - y) / h) * 1000)}`;
  let d = `M${n(p[0])}`;
  for (let i = 1; i < p.length - 1; i++) d += `Q${n(p[i])} ${n([(p[i][0] + p[i + 1][0]) / 2, (p[i][1] + p[i + 1][1]) / 2])}`;
  return { k: 'pen', x: r2(x), y: r2(y), w: r2(w), h: r2(h), d: d + `L${n(p[p.length - 1])}`, ...penStyle(pen, false) };
}
/** nét, màu, nền của bút → thuộc tính hình. Hình có nền nằm sau chữ, trừ khi phần đó có dải màu (dải màu sẽ che mất hình) */
export const penStyle = (p: HfPen, band: boolean) => ({ s: p.s, lw: p.lw, c: p.c, ...(p.f ? { f: p.f, ...(band ? {} : { b: 1 as const }) } : {}) });
/** Hình của một phần trên một trang: back = các hình nằm sau chữ (vẽ ở lớp giấy), ngược lại vẽ trên lớp đầu/chân trang */
export function HfShapes({ list, part, back }: { list?: HfShape[]; part: HfPartKey; back: boolean }) {
  if (!list?.some((s) => !!s.b === back)) return null;
  return <svg className="hf-shapes" aria-hidden="true">{list.map((s, i) => (!!s.b === back ? <g key={i} data-hs={part + i}><ShapeG s={s} /></g> : null))}</svg>;
}
/** mẫu nét cho menu */
export const lineDemo = (s: HfLineStyle, pt = 1, c = '#000000') => <svg className="hf-demo hf-ld" viewBox="0 0 60 14" width={60} height={14}>{s === 'wave' ? <path d="M2 7Q5 1 8 7T14 7T20 7T26 7T32 7T38 7T44 7T50 7T56 7" fill="none" stroke={c} strokeWidth={Math.max(1, pt)} /> : <ShapeG s={{ k: 'line', x: 2, y: 7, w: 56, h: 0, s, lw: pt, c }} />}</svg>;

/* ---------- ghi DOCX ---------- */
const hex = (c: string) => c.replace('#', '').toUpperCase(), EMU = 9525;
export type HfGeo = { tw: number; ml: number; mr: number; compat: number };
const bdXml = (tag: string, ln: { s: HfLineStyle | 'none'; w: number; c: string } | undefined, on = true) => (ln && on && ln.s !== 'none' ? `<w:${tag} w:val="${TO_VAL[ln.s]}" w:sz="${Math.max(2, Math.round(ln.w * 8))}" w:space="0" w:color="${hex(ln.c)}"/>` : `<w:${tag} w:val="nil"/>`);
const mar = (tag: string, t: number, l: number, b: number, r: number) => `<w:${tag}><w:top w:w="${t}" w:type="dxa"/><w:left w:w="${l}" w:type="dxa"/><w:bottom w:w="${b}" w:type="dxa"/><w:right w:w="${r}" w:type="dxa"/></w:${tag}>`;
const LOOK = '<w:tblLook w:val="0000"/>', tw = (pt: number) => Math.round(pt * 20);
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
/** Điểm dừng tab giữa, phải của dòng chữ. Bỏ hai điểm dừng 4680, 9360 của kiểu Header/Footer: còn chúng thì dấu tab thứ hai dừng ở giữa trang, chữ ô phải nằm sai chỗ trong Word */
export const hfTabs = (mid: number, right: number) => `<w:tabs>${[[mid, 'center'], [right, 'right'], ...[4680, 9360].filter((v) => v !== mid && v !== right).map((v) => [v, 'clear'])].sort((a, b) => +a[0] - +b[0]).map(([p, v]) => `<w:tab w:val="${v}" w:pos="${p}"/>`).join('')}</w:tabs>`;
/** Bảng khung của phần có thiết kế. lines: XML các dòng chữ của ba ô, one: mỗi ô một dòng, không ảnh → một đoạn dùng điểm dừng tab như thường */
export function designXml(x0: HfDeco, hdr: boolean, g: HfGeo, pStyle: string, lines: string[][], one: boolean, cellLines: (t: string, dark: boolean) => string[]): string {
  const x = faded(x0), wide = !!(x.wide && x.fill), W = wide ? g.tw + g.ml + g.mr : g.tw, ip = tw(insetOf(x)), L = wide ? g.ml : ip, R = wide ? g.mr : ip, pv = tw(padOf(x)), cols = x.cols ?? 3, tb = x.tb;
  const sd = x.ln ? sidesOf(x.ln.p, hdr) : null, ln = x.ln;
  // chế độ tương thích < 15: tblInd tính tới mép chữ của ô đầu, không phải mép bảng
  const ind = (wide ? -g.ml : 0) + (g.compat < 15 ? L : 0);
  const sideLn = (far: boolean) => (ln && ln.p === 'box' && far ? { ...ln, s: flip(ln.s) } : ln);
  const shd = x.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${hex(x.fill)}"/>` : '', va = `<w:vAlign w:val="${hdr ? 'bottom' : 'top'}"/>`;
  const p0 = '<w:spacing w:before="0" w:after="0"/>', para = (jc: string, run: string, tabs = '') => `<w:p><w:pPr>${pStyle}${tabs}${p0}<w:jc w:val="${jc}"/></w:pPr>${run}</w:p>`;
  const inner = W - L - R; // bề rộng chữ
  const tcs: string[] = [], ws: number[] = [], bot = tb ? 0 : pv;
  const cell = (w: number, i: number, n: number, body: string) => { ws.push(w); tcs.push(`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${shd}${mar('tcMar', pv, i ? 0 : L, bot, i === n - 1 ? R : 0)}${va}</w:tcPr>${body}</w:tc>`); };
  const many = (a: string[], jc: string) => (a.length ? a : ['']).map((l) => para(jc, l)).join('');
  if (cols === 1) cell(W, 0, 1, many(lines[1], 'center'));
  else if (cols === 2) { const h = Math.round(inner / 2); cell(h + L, 0, 2, many(lines[0], 'left')); cell(W - h - L, 1, 2, many(lines[2], 'right')); }
  else if (cols === 0) { /* chỉ có bảng */ }
  else if (one) cell(W, 0, 1, para('left', `${lines[0][0] ?? ''}<w:r><w:tab/></w:r>${lines[1][0] ?? ''}<w:r><w:tab/></w:r>${lines[2][0] ?? ''}`, hfTabs(Math.round(inner / 2), inner)));
  else { const wt = lines.map((l) => (l.some(Boolean) ? 3 : 1)), S = wt.reduce((a, b) => a + b, 0), a = Math.round((inner * wt[0]) / S), b = Math.round((inner * wt[1]) / S); cell(a + L, 0, 3, many(lines[0], 'left')); cell(b, 1, 3, many(lines[1], 'center')); cell(W - a - L - b, 2, 3, many(lines[2], 'right')); }
  let row2 = '';
  if (tb) {
    if (!ws.length) ws.push(W);
    const sum = tb.ws.reduce((a, b) => a + b, 0) || 1, cw = tb.ws.map((v) => Math.round((inner * v) / sum)); cw[cw.length - 1] += inner - cw.reduce((a, b) => a + b, 0);
    const b = tb.ln, dg = (d = 0) => (d ? `<w:tcBorders>${d & 1 ? bdXml('tl2br', b.s === 'none' ? { ...b, s: 'single' } : b) : ''}${d & 2 ? bdXml('tr2bl', b.s === 'none' ? { ...b, s: 'single' } : b) : ''}</w:tcBorders>` : '');
    const rows = tb.t.map((r) => `<w:tr>${r.map((q, i) => `<w:tc><w:tcPr><w:tcW w:w="${cw[i]}" w:type="dxa"/>${dg(q.d)}${q.f ? `<w:shd w:val="clear" w:color="auto" w:fill="${hex(q.f)}"/>` : ''}<w:vAlign w:val="center"/></w:tcPr>${cellLines(q.t, !!q.f).map((l) => para(q.a === 'c' ? 'center' : q.a === 'r' ? 'right' : 'left', l)).join('')}</w:tc>`).join('')}</w:tr>`).join('');
    const nested = `<w:tbl><w:tblPr><w:tblW w:w="${inner}" w:type="dxa"/>${g.compat < 15 ? '<w:tblInd w:w="80" w:type="dxa"/>' : ''}<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((t) => bdXml(t, b)).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/>${mar('tblCellMar', 20, 80, 20, 80)}${LOOK}<w:tblCaption w:val="P.Office bảng"/></w:tblPr><w:tblGrid>${cw.map((v) => `<w:gridCol w:w="${v}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
    row2 = `<w:tr><w:tc><w:tcPr><w:tcW w:w="${W}" w:type="dxa"/>${ws.length > 1 ? `<w:gridSpan w:val="${ws.length}"/>` : ''}${shd}${mar('tcMar', cols === 0 ? pv : 40, L, pv, R)}</w:tcPr>${nested}<w:p><w:pPr>${pStyle}<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p></w:tc></w:tr>`;
  }
  const meta: Record<string, unknown> = { cols, pad: x.pad, ink: x.ink, wide: wide ? 1 : undefined, p: ln?.p, s: ln?.s,
    // độ đậm nhạt: tệp ghi màu đã pha, màu gốc để ở đây; sửa bằng Word (màu trong tệp khác màu đã pha) thì theo tệp
    ...(x0.op ? { op: x0.op, of: x0.op.f ? x0.fill : undefined, ol: x0.op.l ? x0.ln?.c : undefined, ob: x0.op.b && x0.tb ? [x0.tb.ln.c, ...x0.tb.t.map((r) => r.map((q) => q.f ?? ''))] : undefined } : {}) };
  return `<w:tbl><w:tblPr><w:tblW w:w="${W}" w:type="dxa"/>${ind ? `<w:tblInd w:w="${ind}" w:type="dxa"/>` : ''}<w:tblBorders>${bdXml('top', sideLn(false), !!sd?.t)}${bdXml('left', sideLn(false), !!sd?.l && !wide)}${bdXml('bottom', sideLn(true), !!sd?.b)}${bdXml('right', sideLn(true), !!sd?.r && !wide)}<w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders><w:tblLayout w:type="fixed"/>${mar('tblCellMar', 0, 0, 0, 0)}${LOOK}<w:tblCaption w:val="P.Office"/><w:tblDescription w:val="${esc(JSON.stringify(meta))}"/></w:tblPr><w:tblGrid>${ws.map((v) => `<w:gridCol w:w="${v}"/>`).join('')}</w:tblGrid>${tcs.length ? `<w:tr>${tcs.join('')}</w:tr>` : ''}${row2}</w:tbl><w:p><w:pPr>${pStyle}<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>`;
}
let shapeId = 9500;
/** tên ảnh đặt tự do trong tệp: dấu để đọc lại đúng loại này */
export const PIC_NAME = 'Ảnh đầu chân trang';
/** Các hình vẽ → run neo theo trang giấy (đặt trong một đoạn bất kỳ của phần) */
export function shapesXml(list?: HfShape[], picRid?: (src: string) => string): string {
  return (list ?? []).map((s, i) => {
    const al = s.o !== undefined && s.o < 0.999 ? Math.round(s.o * 100000) : 0;
    if (s.k === 'pic') {
      const rid = s.src ? picRid?.(s.src) : ''; if (!rid) return '';
      const b = boxOf(s), E = (v: number) => Math.round(v * EMU), id = shapeId++, nm = `${PIC_NAME} ${i + 1}`;
      return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251670000 + i * 1024}" behindDoc="${s.b ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${E(b.x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${E(b.y)}</wp:posOffset></wp:positionV><wp:extent cx="${E(b.w)}" cy="${E(b.h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="${nm}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${nm}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}">${al ? `<a:alphaModFix amt="${al}"/>` : ''}</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm${s.rot ? ` rot="${Math.round(s.rot * 60000)}"` : ''}><a:off x="0" y="0"/><a:ext cx="${E(b.w)}" cy="${E(b.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    }
    const b = boxOf(s), E = (v: number) => Math.round(v * EMU), cx = E(b.w), cy = E(b.h), line = s.k === 'line' || s.k === 'arrow', W = Math.max(1, s.lw * PX);
    const cm = s.k === 'pen' ? '' : s.s === 'double' ? 'dbl' : s.s === 'triple' ? 'tri' : s.s === 'thickthin' ? 'thickThin' : s.s === 'thinthick' ? 'thinThick' : '';
    const lw = cm ? comp(s.s, W).T : s.lw * PX, pd = s.s === 'dash' ? 'dash' : s.s === 'dot' ? 'sysDot' : s.s === 'dashdot' ? 'dashDot' : '';
    const clr = (c: string) => `<a:srgbClr val="${hex(c)}"${al ? `><a:alpha val="${al}"/></a:srgbClr>` : '/>'}`;
    const prst = { line: 'line', arrow: 'straightConnector1', rect: 'rect', round: 'roundRect', oval: 'ellipse', pen: '', pic: '' }[s.k];
    const geom = s.k === 'pen' ? custGeomXml(s.d ?? '') : `<a:prstGeom prst="${prst}"><a:avLst>${s.k === 'round' ? '<a:gd name="adj" fmla="val 25000"/>' : ''}</a:avLst></a:prstGeom>`;
    const xf = `<a:xfrm${s.rot ? ` rot="${Math.round(s.rot * 60000)}"` : ''}${line && s.w < 0 ? ' flipH="1"' : ''}${line && s.h < 0 ? ' flipV="1"' : ''}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
    const id = shapeId++;
    return `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251670000 + i * 1024}" behindDoc="${s.b ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${E(b.x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${E(b.y)}</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Hình đầu chân trang ${i + 1}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>${line ? '<wps:cNvCnPr/>' : '<wps:cNvSpPr/>'}<wps:spPr>${xf}${geom}${s.f && !line ? `<a:solidFill>${clr(s.f)}</a:solidFill>` : '<a:noFill/>'}<a:ln w="${E(lw)}"${s.k === 'pen' ? ' cap="rnd"' : ''}${cm ? ` cmpd="${cm}"` : ''}><a:solidFill>${clr(s.c)}</a:solidFill>${pd ? `<a:prstDash val="${pd}"/>` : ''}${s.k === 'pen' ? '<a:round/>' : s.k === 'rect' ? '<a:miter lim="800000"/>' : ''}${s.k === 'arrow' ? '<a:tailEnd type="arrow"/>' : ''}</a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>`;
  }).join('');
}

/* ---------- đọc DOCX ---------- */
/** khổ trang (px) để quy vị trí neo về góc trang giấy; first: hình neo ở đoạn đầu của đầu trang */
export type HfPage = { w: number; h: number; ml: number; mr: number; mt: number; mb: number; hd: number };
const HEX6 = /^#[0-9a-f]{6}$/i;
/** Hình đơn đọc từ tệp → hình của đầu/chân trang; null khi là loại chưa sửa được ở đây (nhóm, hộp chữ, mũi tên khối…) */
export function shapeFrom(r: ReadShape, dr: Element, g: HfPage, hdr: boolean, firstP: boolean): HfShape | null {
  const { ws, anc } = r; if (!anc || ws.k !== 'sp' || r.tx.length || !(ws.w || ws.h) || (ws.fill && !['none', 'solid'].includes(ws.fill.kind))) return null;
  const base = (page: number, a: number, len: number, off: number, al: string | undefined, sz: number) => (al === 'left' || al === 'top' || al === 'inside' ? a : al === 'center' ? a + (len - sz) / 2 : al === 'right' || al === 'bottom' || al === 'outside' ? a + len - sz : a + off + page * 0);
  const H: Record<string, [number, number]> = { page: [0, g.w], margin: [g.ml, g.w - g.ml - g.mr], column: [g.ml, g.w - g.ml - g.mr], leftMargin: [0, g.ml], rightMargin: [g.w - g.mr, g.mr] };
  const V: Record<string, [number, number]> = { page: [0, g.h], margin: [g.mt, g.h - g.mt - g.mb], topMargin: [0, g.mt], bottomMargin: [g.h - g.mb, g.mb], ...(hdr && firstP ? { paragraph: [g.hd, 0], line: [g.hd, 0] } : {}) };
  const a = H[anc.hr], b = V[anc.vr]; if (!a || !b || anc.px !== undefined || anc.py !== undefined) return null;
  const x = r2(base(0, a[0], a[1], anc.x, anc.ha, ws.w)), y = r2(base(0, b[0], b[1], anc.y, anc.va, ws.h));
  // độ trong suốt chung của nền và nét → độ đậm nhạt của hình; hai mức khác nhau thì để như hình của tệp
  const op = [ws.fill?.kind === 'solid' ? parseColor(ws.fill.c).a : null, ws.ln ? parseColor(ws.ln.c).a : null].filter((v): v is number => v !== null), o = op[0] ?? 1; if (op.some((v) => Math.abs(v - o) > 0.01)) return null;
  const solid = (c: string) => (o < 0.999 ? withAlpha(c, 1) : c);
  const f = ws.fill?.kind === 'solid' && HEX6.test(solid(ws.fill.c)) ? solid(ws.fill.c).toUpperCase() : undefined; if (ws.fill?.kind === 'solid' && !f) return null;
  const ln = ws.ln && { ...ws.ln, c: solid(ws.ln.c) }; if (!ln && !f) return null; if (ln && !HEX6.test(ln.c)) return null;
  const le = Array.from(dr.getElementsByTagNameNS('*', 'ln'))[0], cm = le?.getAttribute('cmpd') ?? '', pd = ln?.dn ?? ln?.pd ?? '';
  const s: HfLineStyle = cm === 'dbl' ? 'double' : cm === 'tri' ? 'triple' : cm === 'thickThin' ? 'thickthin' : cm === 'thinThick' ? 'thinthick' : /DashDot|dashDot/.test(pd) ? 'dashdot' : /ash/.test(pd) ? 'dash' : /ot$/.test(pd) ? 'dot' : 'single';
  const T = ln ? ln.w : 0, Wx = s === 'double' ? T / 3 : s === 'triple' ? T / 5 : s === 'thickthin' || s === 'thinthick' ? Math.max(T - 2, (T * 3) / 5) : T;
  const st = { s, lw: r2(Wx / PX), c: ln ? ln.c.toUpperCase() : f!, ...(f ? { f } : {}), ...(anc.behind ? { b: 1 as const } : {}), ...(ws.rot ? { rot: ws.rot } : {}), ...(o < 0.999 ? { o: Math.round(o * 100) / 100 } : {}) };
  if (ws.d) return ws.fh || ws.fv ? null : { k: 'pen', x, y, w: Math.max(1, ws.w), h: Math.max(1, ws.h), d: ws.d, ...st };
  const p = ws.prst ?? '';
  if (p === 'line' || p === 'straightConnector1') {
    const L: HfShape = { k: ln?.tail || ln?.head ? 'arrow' : 'line', x: ws.fh ? x + ws.w : x, y: ws.fv ? y + ws.h : y, w: ws.fh ? -ws.w : ws.w, h: ws.fv ? -ws.h : ws.h, ...st };
    delete L.f; return ln?.head && !ln.tail ? { ...L, x: r2(L.x + L.w), y: r2(L.y + L.h), w: -L.w, h: -L.h } : L;
  }
  const k = ({ rect: 'rect', roundRect: 'round', ellipse: 'oval' } as Record<string, HfShape['k']>)[p];
  return k ? { k, x, y, w: ws.w, h: ws.h, ...st } : null;
}
