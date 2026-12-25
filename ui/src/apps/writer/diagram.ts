/* Hình SVG của sơ đồ (Chèn › Sơ đồ). Chữ dài tự xuống dòng trong ô, ô cao theo chữ nhiều nhất. */
import type { DiagramKind } from './gfx';

const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;');
let cv: CanvasRenderingContext2D | null = null;
const width = (t: string, font: string) => { cv ??= document.createElement('canvas').getContext('2d'); if (!cv) return t.length * 7; cv.font = font; return cv.measureText(t).width; };
/** chia chữ thành dòng vừa bề rộng w; từ dài quá một dòng thì ngắt giữa từ */
export function wrapText(t: string, w: number, font: string, m = width): string[] {
  const L: string[] = []; let cur = '';
  for (let word of t.split(/\s+/).filter(Boolean)) {
    const j = cur ? cur + ' ' + word : word;
    if (m(j, font) <= w) { cur = j; continue; }
    if (cur) L.push(cur);
    while (m(word, font) > w && word.length > 1) { let k = word.length - 1; while (k > 1 && m(word.slice(0, k), font) > w) k--; L.push(word.slice(0, k)); word = word.slice(k); }
    cur = word;
  }
  if (cur || !L.length) L.push(cur);
  return L;
}
const LH = 15;
const lines = (L: string[], x: number, cy: number, attr: string) => `<text ${attr}>${L.map((s, i) => `<tspan x="${x}" y="${(cy + 4 + (i - (L.length - 1) / 2) * LH).toFixed(1)}">${esc(s)}</tspan>`).join('')}</text>`;
const ON = 'text-anchor="middle" fill="#fff" font-weight="700"', B = 'bold 12px Arial', N = '12px Arial';

export function diagramSvg(kind: DiagramKind, items: string[], color: string): string {
  const n = Math.max(1, items.length), tall = (Ls: string[][], min: number, pad = 14) => Math.max(min, ...Ls.map((l) => l.length * LH + pad));
  const open = (w: number, h: number) => `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="Arial" font-size="12">`;
  if (kind === 'process') {
    const bw = 110, gap = 34, W = n * bw + (n - 1) * gap + 8, Ls = items.map((t) => wrapText(t, bw - 12, B)), h = tall(Ls, 54), m = 8 + h / 2;
    return open(W, h + 16) + Ls.map((l, i) => { const x = 4 + i * (bw + gap); return `<rect x="${x}" y="8" width="${bw}" height="${h}" rx="8" fill="${color}"/>${lines(l, x + bw / 2, m, ON)}` + (i < n - 1 ? `<path d="M${x + bw + 6} ${m}h${gap - 14}m-8 -7 8 7-8 7" fill="none" stroke="#64748b" stroke-width="2.5"/>` : ''); }).join('') + '</svg>';
  }
  if (kind === 'cycle') {
    const Ls = items.map((t) => wrapText(t, 84, B)), h = tall(Ls, 36, 10), R = n > 5 ? 90 + (n - 5) * 22 : Math.max(90, h * 1.4), cx = R + 60, cy = R + h / 2 + 8;
    return open(cx * 2, cy * 2) + `<circle cx="${cx}" cy="${cy}" r="${R}" fill="none" stroke="#cbd5e1" stroke-width="3" stroke-dasharray="8 6"/>` + Ls.map((l, i) => { const a = -Math.PI / 2 + (i / n) * Math.PI * 2, x = Math.round(cx + R * Math.cos(a)), y = Math.round(cy + R * Math.sin(a)); return `<rect x="${x - 48}" y="${y - h / 2}" width="96" height="${h}" rx="${Math.min(18, h / 2)}" fill="${color}"/>${lines(l, x, y, ON)}`; }).join('') + '</svg>';
  }
  if (kind === 'hierarchy') {
    const kids = items.slice(1), bw = 104, gap = 14, W = Math.max(158, kids.length * (bw + gap)), mid = W / 2, x0 = (W - kids.length * (bw + gap)) / 2 + gap / 2;
    const top = wrapText(items[0] ?? '', 138, B), th = tall([top], 40, 12), Ls = kids.map((t) => wrapText(t, bw - 12, N)), h = tall(Ls, 40, 12), y1 = 6 + th, y2 = y1 + 50;
    return open(W, y2 + (kids.length ? h : -44) + 8) + `<rect x="${mid - 75}" y="6" width="150" height="${th}" rx="6" fill="${color}"/>${lines(top, mid, 6 + th / 2, ON)}` + Ls.map((l, i) => { const x = x0 + i * (bw + gap); return `<path d="M${mid} ${y1}V${y1 + 24}H${x + bw / 2}V${y2}" fill="none" stroke="#94a3b8" stroke-width="2"/><rect x="${x}" y="${y2}" width="${bw}" height="${h}" rx="6" fill="#fff" stroke="${color}" stroke-width="2"/>${lines(l, x + bw / 2, y2 + h / 2, 'text-anchor="middle" fill="#1e293b"')}`; }).join('') + '</svg>';
  }
  const Ls = items.map((t) => wrapText(t, 284, N)); let y = 4;
  const body = Ls.map((l, i) => { const h = tall([l], 36, 14), a = `<rect x="2" y="${y}" width="40" height="${h}" rx="6" fill="${color}"/>${lines([String(i + 1)], 22, y + h / 2, ON)}<rect x="48" y="${y}" width="308" height="${h}" rx="6" fill="#f1f5f9"/>${lines(l, 60, y + h / 2, 'fill="#1e293b"')}`; y += h + 8; return a; }).join('');
  return open(360, y) + body + '</svg>';
}
