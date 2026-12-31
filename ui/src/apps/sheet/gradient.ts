/* Tô chuyển màu của ô (Hiệu ứng tô của Excel, 31/12/2026): <gradientFill> trong styles.xml, kiểu thẳng (degree) và kiểu ô chữ nhật (path: left/right/top/bottom).
   Kiểu thẳng vẽ bằng linear-gradient; kiểu từ góc, từ tâm CSS không có nên vẽ bằng SVG gồm bốn mảnh quanh ô chữ nhật bên trong. */
import type { GradFill } from './model';

export type GradKind = 'h' | 'v' | 'up' | 'down' | 'corner' | 'center';
export const GRAD_KINDS: [GradKind, string][] = [['h', 'Ngang'], ['v', 'Dọc'], ['up', 'Chéo lên'], ['down', 'Chéo xuống'], ['corner', 'Từ góc'], ['center', 'Từ tâm']];
const DEG: Partial<Record<GradKind, number>> = { h: 90, v: 0, up: 45, down: 135 };
const CORNER: [number, number, number, number][] = [[0, 0, 0, 0], [1, 1, 0, 0], [0, 0, 1, 1], [1, 1, 1, 1]]; // trái, phải, trên, dưới
/** số biến thể: Từ tâm chỉ có hai như Excel */
export const variants = (k: GradKind) => (k === 'center' ? 2 : 4);
export function makeGrad(k: GradKind, v: number, c1: string, c2: string): GradFill {
  const two = (a: string, b: string): [number, string][] => [[0, a], [1, b]], three = (a: string, b: string): [number, string][] => [[0, a], [0.5, b], [1, a]];
  if (k === 'corner') return { box: CORNER[v] ?? CORNER[0], st: two(c1, c2) };
  if (k === 'center') return { box: [0.5, 0.5, 0.5, 0.5], st: v ? two(c1, c2) : two(c2, c1) };
  return { deg: DEG[k], st: v === 0 ? two(c1, c2) : v === 1 ? two(c2, c1) : v === 2 ? three(c1, c2) : three(c2, c1) };
}
/** đọc lại kiểu, biến thể, hai màu của phần tô đang có (null = kiểu tô ngoài các mẫu của hộp thoại) */
export function readGrad(g?: GradFill): { k: GradKind; v: number; c1: string; c2: string } | null {
  if (!g || g.st.length < 2) return null;
  const same = (a: GradFill) => JSON.stringify([a.deg ?? 0, a.box ?? 0, a.st]) === JSON.stringify([g.deg ?? 0, g.box ?? 0, g.st]);
  const cs = [...new Set(g.st.map((s) => s[1]))]; if (cs.length > 2) return null;
  const [a, b = a] = cs;
  for (const [c1, c2] of [[a, b], [b, a]]) for (const [k] of GRAD_KINDS) for (let v = 0; v < variants(k); v++) if (same(makeGrad(k, v, c1, c2))) return { k, v, c1, c2 };
  return null;
}
const CACHE = new Map<string, string>();
export function gradImage(g: GradFill): string {
  const css = g.st.map(([p, c]) => `${c} ${+(p * 100).toFixed(2)}%`).join(', ');
  if (!g.box) {
    const d = (((g.deg ?? 0) % 360) + 360) % 360;
    // góc 45 và 135 của Excel đi theo đường chéo thật của ô
    return `linear-gradient(${d === 45 ? 'to bottom right' : d === 135 ? 'to bottom left' : d === 225 ? 'to top left' : d === 315 ? 'to top right' : `${90 + d}deg`}, ${css})`;
  }
  const key = JSON.stringify(g), hit = CACHE.get(key); if (hit) return hit;
  const n = (x: number) => +(Math.max(0, Math.min(1, x)) * 100).toFixed(2);
  const [l, r, t, b] = [n(g.box[0]), 100 - n(1 - g.box[1]), n(g.box[2]), 100 - n(1 - g.box[3])];
  const stops = g.st.map(([p, c]) => `<stop offset='${p}' stop-color='${c}'/>`).join('');
  const gr = (id: string, x1: number, y1: number, x2: number, y2: number) => `<linearGradient id='${id}' gradientUnits='userSpaceOnUse' x1='${x1}' y1='${y1}' x2='${x2}' y2='${y2}'>${stops}</linearGradient>`;
  const defs: string[] = [], ps: string[] = [];
  const part = (id: string, on: boolean, gx: [number, number, number, number], pts: string) => { if (on) { defs.push(gr(id, ...gx)); ps.push(`<polygon points='${pts}' fill='url(#${id})'/>`); } };
  part('a', l > 0, [l, 0, 0, 0], `${l},${t} ${l},${b} 0,100 0,0`);
  part('b', r < 100, [r, 0, 100, 0], `${r},${t} ${r},${b} 100,100 100,0`);
  part('c', t > 0, [0, t, 0, 0], `${l},${t} ${r},${t} 100,0 0,0`);
  part('d', b < 100, [0, b, 0, 100], `${l},${b} ${r},${b} 100,100 0,100`);
  const svg = `<svg xmlns='http://www.w3.org/2000/svg' width='100%' height='100%' viewBox='0 0 100 100' preserveAspectRatio='none' shape-rendering='crispEdges'><defs>${defs.join('')}</defs><rect width='100' height='100' fill='${g.st[0][1]}'/>${ps.join('')}</svg>`;
  const url = `url("data:image/svg+xml,${svg.replace(/%/g, '%25').replace(/#/g, '%23').replace(/</g, '%3C').replace(/>/g, '%3E')}")`;
  CACHE.set(key, url);
  return url;
}
