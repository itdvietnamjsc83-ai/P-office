/* Hình có sẵn của Office ngoài nhóm thường dùng (dml.ts › prstPath gọi sang): mũi tên khối, dấu toán, lưu đồ, biểu ngữ, chú thích có đường dẫn.
   Tọa độ px theo khung w × h; adj là số điều chỉnh của tệp (phần 100.000), thiếu thì lấy mặc định của Office. */
export type Geo = { d: string; open?: boolean; inner?: string; /** chú thích có đường dẫn: 0 = khung có viền, 1 = khung không viền */ nb?: 0 | 1 };
export const MORE_ADJ: Record<string, number[]> = {
  bracePair: [8333], quadArrow: [22500, 22500, 22500], leftRightUpArrow: [25000, 25000, 25000], leftUpArrow: [25000, 25000, 25000], bentUpArrow: [25000, 25000, 25000],
  bentArrow: [25000, 25000, 25000, 43750], uturnArrow: [25000, 25000, 25000, 43750, 75000], stripedRightArrow: [50000, 50000],
  curvedRightArrow: [25000, 50000, 25000], curvedLeftArrow: [25000, 50000, 25000], curvedUpArrow: [25000, 50000, 25000], curvedDownArrow: [25000, 50000, 25000],
  rightArrowCallout: [25000, 25000, 25000, 64977], leftArrowCallout: [25000, 25000, 25000, 64977], upArrowCallout: [25000, 25000, 25000, 64977], downArrowCallout: [25000, 25000, 25000, 64977],
  leftRightArrowCallout: [25000, 25000, 25000, 48123], upDownArrowCallout: [25000, 25000, 25000, 48123], quadArrowCallout: [18515, 18515, 18515, 48123],
  circularArrow: [12500, 1142319, 20457681, 10800000, 12500], leftCircularArrow: [12500, -1142319, 1142319, 10800000, 12500],
  mathPlus: [23520], mathMinus: [23520], mathMultiply: [23520], mathDivide: [23520, 5880, 11760], mathEqual: [23520, 11760], mathNotEqual: [23520, 6600000, 11760],
  ribbon: [16667, 50000], ribbon2: [16667, 50000], ellipseRibbon: [25000, 50000, 12500], ellipseRibbon2: [25000, 50000, 12500], verticalScroll: [12500], horizontalScroll: [12500], wave: [12500, 0], doubleWave: [6250, 0],
  ...Object.fromEntries(['borderCallout', 'accentCallout', 'callout', 'accentBorderCallout'].flatMap((k) => [[k + 1, [18750, -8333, 112500, -38333]], [k + 2, [18750, -8333, 18750, -16667, 112500, -46667]], [k + 3, [18750, -8333, 18750, -16667, 100000, -16667, 112963, -8333]]])),
  chord: [2700000, 16200000], sun: [25000], noSmoking: [18750],
};
const r2 = (n: number) => +n.toFixed(2);
type P = [number, number];
/** đường vẽ: M, L là điểm; A là cung (rx, ry, lớn, chiều, x, y); C, Q là đường cong; Z đóng */
type Cmd = ['M' | 'L', number, number] | ['A', number, number, 0 | 1, 0 | 1, number, number] | ['C', number, number, number, number, number, number] | ['Q', number, number, number, number] | ['Z'];
type Path = Cmd[];
const out = (p: Path) => p.map((c) => (c[0] === 'Z' ? 'Z' : c[0] === 'A' ? `A${r2(c[1])},${r2(c[2])} 0 ${c[3]} ${c[4]} ${r2(c[5])},${r2(c[6])}` : c[0] + (c.slice(1) as number[]).map(r2).join(','))).join(' ');
const pl = (...pts: P[]): Path => [...pts.map(([x, y], i): Cmd => [i ? 'L' : 'M', x, y]), ['Z']];
/** đổi tọa độ cả đường: t = hoán vị x, y; fx, fy = lật quanh bề rộng, bề cao mới */
const map = (p: Path, t: boolean, fx = 0, fy = 0): Path => p.map((c): Cmd => {
  if (c[0] === 'Z') return c;
  const pt = (x: number, y: number): P => { const [a, b] = t ? [y, x] : [x, y]; return [fx ? fx - a : a, fy ? fy - b : b]; };
  if (c[0] === 'A') { const turn = +t + +!!fx + +!!fy; const [x, y] = pt(c[5], c[6]); return ['A', t ? c[2] : c[1], t ? c[1] : c[2], c[3], (turn % 2 ? 1 - c[4] : c[4]) as 0 | 1, x, y]; }
  const n = c.slice(1) as number[], o: number[] = []; for (let i = 0; i < n.length; i += 2) o.push(...pt(n[i], n[i + 1]));
  return [c[0], ...o] as unknown as Cmd;
});
const oval = (cx: number, cy: number, rx: number, ry: number, rev = false): Path => [['M', cx - rx, cy], ['A', rx, ry, 1, rev ? 1 : 0, cx + rx, cy], ['A', rx, ry, 1, rev ? 1 : 0, cx - rx, cy], ['Z']];
const box = (x: number, y: number, w: number, h: number) => pl([x, y], [x + w, y], [x + w, y + h], [x, y + h]);
/** lưới n đơn vị của Office → px */
const grid = (p: Path, sx: number, sy: number): Path => p.map((c): Cmd => (c[0] === 'Z' ? c : c[0] === 'A' ? ['A', c[1] * sx, c[2] * sy, c[3], c[4], c[5] * sx, c[6] * sy] : [c[0], ...(c.slice(1) as number[]).map((v, i) => v * (i % 2 ? sy : sx))] as unknown as Cmd));
const SEAL1: P[] = [[10800, 5800], [14522, 0], [14155, 5325], [18380, 4457], [16702, 7315], [21097, 8137], [17607, 10475], [21600, 13290], [16837, 12942], [18145, 18095], [14020, 14457], [13247, 19737], [10532, 14935], [8485, 21600], [7715, 15627], [4762, 17617], [5667, 13937], [135, 14587], [3722, 11775], [0, 8615], [4627, 7617], [370, 2295], [7312, 6320], [8352, 2295]];
const SEAL2: P[] = [[11462, 4342], [14790, 0], [14525, 5777], [18007, 3172], [16380, 6532], [21600, 6645], [16985, 9402], [18270, 11290], [16380, 12310], [18877, 15632], [14640, 14350], [14942, 17370], [12180, 15935], [11612, 18842], [9872, 17370], [8700, 19712], [7527, 18125], [4917, 21600], [4805, 18240], [1285, 17825], [3330, 15370], [0, 12877], [3935, 11592], [1172, 8270], [5372, 7817], [4502, 3625], [8550, 6382], [9722, 1887]];
const cl = (v: number, a: number, b: number) => Math.max(a, Math.min(b, v));

function curvedRight(w: number, h: number, ss: number, a: number[]): { d: Path; inner: Path } {
  const a2 = cl(a[1], 0, (50000 * h) / ss), th = (ss * cl(a[0], 0, a2)) / 1e5, aw = (ss * a2) / 1e5, hR = Math.max(1, h / 2 - (th + aw) / 4), idx = (w * Math.sqrt(Math.max(0, 4 * hR * hR - th * th))) / (2 * hR);
  const ah = cl((ss * a[2]) / 1e5, 0, idx), y3 = hR + th, dy = (Math.sqrt(Math.max(0, w * w - ah * ah)) * hR) / w, y5 = hR + dy, y7 = y3 + dy, dh = (aw - th) / 2, x1 = w - ah, ix = w - idx, iy = hR + th / 2;
  return { d: [['M', w, 0], ['A', w, hR, 0, 0, 0, hR], ['L', 0, y3], ['A', w, hR, 0, 0, x1, y7], ['L', x1, y7 + dh], ['L', w, h - aw / 2], ['L', x1, y5 - dh], ['L', x1, y5], ['A', w, hR, 0, 1, ix, iy], ['A', w, hR, 0, 1, w, th], ['Z']], inner: [['M', 0, hR], ['A', w, hR, 0, 0, ix, iy]] };
}
function rightCallout(w: number, h: number, ss: number, a: number[]): Path {
  const vc = h / 2, dy = (ss * cl(a[1], 0, (50000 * h) / ss)) / 1e5, t = Math.min(dy, (ss * a[0]) / 2e5), x3 = w - Math.min(w, (ss * a[2]) / 1e5), x2 = Math.min(x3, (w * a[3]) / 1e5);
  return pl([0, 0], [x2, 0], [x2, vc - t], [x3, vc - t], [x3, vc - dy], [w, vc], [x3, vc + dy], [x3, vc + t], [x2, vc + t], [x2, h], [0, h]);
}
function twoCallout(w: number, h: number, ss: number, a: number[]): Path {
  const vc = h / 2, hc = w / 2, dy = (ss * cl(a[1], 0, (50000 * h) / ss)) / 1e5, t = Math.min(dy, (ss * a[0]) / 2e5), x1 = Math.min(hc, (ss * a[2]) / 1e5), x4 = w - x1, bx = Math.min(hc - x1, (w * a[3]) / 2e5), x2 = hc - bx, x3 = hc + bx;
  return pl([0, vc], [x1, vc - dy], [x1, vc - t], [x2, vc - t], [x2, 0], [x3, 0], [x3, vc - t], [x4, vc - t], [x4, vc - dy], [w, vc], [x4, vc + dy], [x4, vc + t], [x3, vc + t], [x3, h], [x2, h], [x2, vc + t], [x1, vc + t], [x1, vc + dy]);
}
function ribbon(w: number, h: number, a: number[]): { d: Path; inner: Path } {
  const a1 = cl(a[0], 0, 33333), a2 = cl(a[1], 25000, 75000), e = w / 32, y1 = (h * a1) / 2e5, y2 = (h * a1) / 1e5, y4 = h - y2, y3 = y4 / 2, hR = (h * a1) / 4e5, x2 = w / 2 - (w * a2) / 2e5, x9 = w - x2, x5 = x2 + w / 8, x6 = x9 - w / 8, x3 = x2 + e, x8 = x9 - e, x4 = x5 - e, x7 = x6 + e;
  return {
    d: [['M', 0, 0], ['L', x4, 0], ['A', e, hR, 0, 1, x4, y1], ['L', x3, y1], ['A', e, hR, 0, 0, x3, y2], ['L', x8, y2], ['A', e, hR, 0, 0, x8, y1], ['L', x7, y1], ['A', e, hR, 0, 1, x7, 0], ['L', w, 0], ['L', w - w / 8, y3], ['L', w, y4], ['L', x9, y4], ['L', x9, h - hR], ['A', e, hR, 0, 1, x8, h], ['L', x3, h], ['A', e, hR, 0, 1, x2, h - hR], ['L', x2, y4], ['L', 0, y4], ['L', w / 8, y3], ['Z']],
    inner: [['M', x5, hR], ['L', x5, y2], ['M', x6, hR], ['L', x6, y2], ['M', x2, y4], ['L', x2, y2 - hR], ['M', x9, y4], ['L', x9, y2 - hR]],
  };
}
function arcRibbon(w: number, h: number, a: number[]): { d: Path; inner: Path } {
  const a1 = cl(a[0], 0, 100000), a2 = cl(a[1], 25000, 75000), a3 = cl(a[2], 0, a1), k = (4 * h * a3) / 1e5 / w, y = (x: number) => k * (x - (x * x) / w), rh = (h * (100000 - a1)) / 1e5, off = (h * (a1 - a3)) / 1e5;
  const x2 = w / 2 - (w * a2) / 2e5, x5 = w - x2, x3 = x2 + w / 8, x4 = w - x3, e = w / 8;
  const q = (p: number, n: number, o: number): Cmd => { const m = (p + n) / 2; return ['Q', m, y(p) + k * (1 - (2 * p) / w) * (m - p) + o, n, y(n) + o]; };
  return {
    d: [['M', 0, 0], q(0, x3, 0), ['L', x2, y(x2) + off], q(x2, x5, off), ['L', x4, y(x4)], q(x4, w, 0), ['L', w - e, y(e) + rh / 2], ['L', w, rh], q(w, x5, rh), ['L', x5, y(x5) + off + rh], q(x5, x2, off + rh), ['L', x2, y(x2) + rh], q(x2, 0, rh), ['L', e, y(e) + rh / 2], ['Z']],
    inner: [['M', x2, y(x2) + off], ['L', x2, y(x2) + rh], ['M', x5, y(x5) + off], ['L', x5, y(x5) + rh], ['M', x3, y(x3)], ['L', x3, y(x3) + off], ['M', x4, y(x4)], ['L', x4, y(x4) + off]],
  };
}
function scroll(w: number, h: number, a: number): { d: Path; inner: Path } {
  const c = (Math.min(w, h) * cl(a, 0, 25000)) / 1e5, b = c / 2, q = c / 4, x3 = c + b, x4 = 2 * c, x6 = w - c, x7 = w - b, y3 = h - c, y4 = h - b;
  return {
    d: [['M', 0, y4], ['A', b, b, 0, 1, b, y3], ['L', c, y3], ['L', c, b], ['A', b, b, 0, 1, x3, 0], ['L', x7, 0], ['A', b, b, 0, 1, x7, c], ['L', x6, c], ['L', x6, y4], ['A', b, b, 0, 1, x6 - b, h], ['L', b, h], ['A', b, b, 0, 1, 0, y4], ['Z']],
    inner: [['M', x3, 0], ['A', b, b, 0, 1, x3, c], ['A', q, q, 0, 1, x3, b], ['L', x4, b], ['M', x6, c], ['L', x3, c], ['M', b, y3], ['A', q, q, 0, 1, b, y4], ['L', c, y4], ['M', b, h], ['A', b, b, 0, 0, c, y4], ['L', c, y3]],
  };
}
function ringArrow(w: number, h: number, ss: number, a: number[]): Path {
  const th = (ss * a[0]) / 1e5, head = (ss * a[4]) / 1e5, rx = Math.max(1, w / 2 + th / 2 - head), ry = Math.max(1, h / 2 + th / 2 - head), D = Math.PI / 180 / 60000, st = a[3] * D, en = a[2] * D, tip = en + a[1] * D;
  const at = (g: number, o: number): P => [w / 2 + (rx + o) * Math.cos(g), h / 2 + (ry + o) * Math.sin(g)]; let sw = en - st; if (sw <= 0) sw += Math.PI * 2; const L = sw > Math.PI ? 1 : 0;
  return [['M', ...at(st, 0)], ['A', rx, ry, L, 1, ...at(en, 0)], ['L', ...at(en, head - th / 2)], ['L', ...at(tip, -th / 2)], ['L', ...at(en, -th / 2 - head)], ['L', ...at(en, -th)], ['A', rx - th, ry - th, L, 0, ...at(st, -th)], ['Z']];
}
/** hình của Office chưa có ở prstPath; null = không biết */
export function morePath(prst: string, w: number, h: number, adj: number[]): Geo | null {
  const def = MORE_ADJ[prst] ?? [], a = def.map((v, i) => adj[i] ?? v), ss = Math.max(0.01, Math.min(w, h)), hc = w / 2, vc = h / 2;
  const g = (p: Path, inner?: Path): Geo => ({ d: out(p), ...(inner ? { inner: out(inner) } : {}) }), S = (i: number, k = 1e5) => (ss * a[i]) / k;
  switch (prst) {
    case 'bracePair': { const x = S(0), X = w - x; return { d: out([['M', 2 * x, h], ['A', x, x, 0, 1, x, h - x], ['L', x, vc + x], ['A', x, x, 0, 0, 0, vc], ['A', x, x, 0, 0, x, vc - x], ['L', x, x], ['A', x, x, 0, 1, 2 * x, 0], ['M', w - 2 * x, 0], ['A', x, x, 0, 1, X, x], ['L', X, vc - x], ['A', x, x, 0, 0, w, vc], ['A', x, x, 0, 0, X, vc + x], ['L', X, h - x], ['A', x, x, 0, 1, w - 2 * x, h]]), open: true }; }
    case 'quadArrow': { const x = S(2), b = S(1), t = S(0, 2e5); return g(pl([0, vc], [x, vc - b], [x, vc - t], [hc - t, vc - t], [hc - t, x], [hc - b, x], [hc, 0], [hc + b, x], [hc + t, x], [hc + t, vc - t], [w - x, vc - t], [w - x, vc - b], [w, vc], [w - x, vc + b], [w - x, vc + t], [hc + t, vc + t], [hc + t, h - x], [hc + b, h - x], [hc, h], [hc - b, h - x], [hc - t, h - x], [hc - t, vc + t], [x, vc + t], [x, vc + b])); }
    case 'leftRightUpArrow': { const x = S(2), b = S(1), t = S(0, 2e5), y = h - b; return g(pl([0, y], [x, h - 2 * b], [x, y - t], [hc - t, y - t], [hc - t, x], [hc - b, x], [hc, 0], [hc + b, x], [hc + t, x], [hc + t, y - t], [w - x, y - t], [w - x, h - 2 * b], [w, y], [w - x, h], [w - x, y + t], [x, y + t], [x, h])); }
    case 'leftUpArrow': { const x = S(2), b = S(1), t = S(0, 2e5), X = w - b, Y = h - b; return g(pl([0, Y], [x, h - 2 * b], [x, Y - t], [X - t, Y - t], [X - t, x], [w - 2 * b, x], [X, 0], [w, x], [X + t, x], [X + t, Y + t], [x, Y + t], [x, h])); }
    case 'bentUpArrow': { const y = S(2), b = S(1), t = S(0, 2e5), X = w - b; return g(pl([0, h - 2 * t], [X - t, h - 2 * t], [X - t, y], [w - 2 * b, y], [X, 0], [w, y], [X + t, y], [X + t, h], [0, h])); }
    case 'bentArrow': {
      const th = S(0), aw = S(1), dh = aw - th / 2, ah = S(2), bd = Math.min(S(3), Math.min(w - ah, h - dh)), b2 = Math.max(0, bd - th), x4 = w - ah, y3 = dh + th;
      return g([['M', 0, h], ['L', 0, dh + bd], ['A', bd, bd, 0, 1, bd, dh], ['L', x4, dh], ['L', x4, 0], ['L', w, aw], ['L', x4, y3 + dh], ['L', x4, y3], ['L', th + b2, y3], ['A', b2, b2, 0, 0, th, y3 + b2], ['L', th, h], ['Z']]);
    }
    case 'uturnArrow': {
      const th = S(0), aw = S(1), dh = aw - th / 2, y5 = (h * a[4]) / 1e5, y4 = y5 - S(2), x9 = w - dh, bd = Math.max(0, Math.min(S(3), Math.min(x9 / 2, y4))), b2 = Math.max(0, bd - th), x8 = w - aw, x7 = x9 - th;
      return g([['M', 0, h], ['L', 0, bd], ['A', bd, bd, 0, 1, bd, 0], ['L', x9 - bd, 0], ['A', bd, bd, 0, 1, x9, bd], ['L', x9, y4], ['L', w, y4], ['L', x8, y5], ['L', x8 - aw, y4], ['L', x7, y4], ['L', x7, th + b2], ['A', b2, b2, 0, 0, x7 - b2, th], ['L', th + b2, th], ['A', b2, b2, 0, 0, th, th + b2], ['L', th, h], ['Z']]);
    }
    case 'stripedRightArrow': { const x4 = (ss * 5) / 32, x5 = w - Math.min(S(1), w - x4), t = (h * a[0]) / 2e5; return g([...box(0, vc - t, ss / 32, 2 * t), ...box(ss / 16, vc - t, ss / 16, 2 * t), ...pl([x4, vc - t], [x5, vc - t], [x5, 0], [w, vc], [x5, h], [x5, vc + t], [x4, vc + t])]); }
    case 'curvedRightArrow': { const c = curvedRight(w, h, ss, a); return g(c.d, c.inner); }
    case 'curvedLeftArrow': { const c = curvedRight(w, h, ss, a); return g(map(c.d, false, w), map(c.inner, false, w)); }
    case 'curvedDownArrow': { const c = curvedRight(h, w, ss, a); return g(map(c.d, true), map(c.inner, true)); }
    case 'curvedUpArrow': { const c = curvedRight(h, w, ss, a); return g(map(c.d, true, 0, h), map(c.inner, true, 0, h)); }
    case 'rightArrowCallout': return g(rightCallout(w, h, ss, a));
    case 'leftArrowCallout': return g(map(rightCallout(w, h, ss, a), false, w));
    case 'downArrowCallout': return g(map(rightCallout(h, w, ss, a), true));
    case 'upArrowCallout': return g(map(rightCallout(h, w, ss, a), true, 0, h));
    case 'leftRightArrowCallout': return g(twoCallout(w, h, ss, a));
    case 'upDownArrowCallout': return g(map(twoCallout(h, w, ss, a), true));
    case 'quadArrowCallout': {
      const x = S(2), b = S(1), t = S(0, 2e5), bx = Math.min(hc - x, (w * a[3]) / 2e5), by = Math.min(vc - x, (h * a[3]) / 2e5), L = hc - bx, R = hc + bx, T = vc - by, B = vc + by;
      return g(pl([0, vc], [x, vc - b], [x, vc - t], [L, vc - t], [L, T], [hc - t, T], [hc - t, x], [hc - b, x], [hc, 0], [hc + b, x], [hc + t, x], [hc + t, T], [R, T], [R, vc - t], [w - x, vc - t], [w - x, vc - b], [w, vc], [w - x, vc + b], [w - x, vc + t], [R, vc + t], [R, B], [hc + t, B], [hc + t, h - x], [hc + b, h - x], [hc, h], [hc - b, h - x], [hc - t, h - x], [hc - t, B], [L, B], [L, vc + t], [x, vc + t], [x, vc + b]));
    }
    case 'circularArrow': return g(ringArrow(w, h, ss, a));
    case 'leftCircularArrow': return g(map(ringArrow(w, h, ss, [a[0], -a[1], 32400000 - a[2] + (a[2] > 32400000 ? 21600000 : 0), 32400000 - a[3], a[4]]), false, w));
    case 'mathPlus': { const x = (w * 73490) / 2e5, y = (h * 73490) / 2e5, t = S(0, 2e5); return g(pl([hc - x, vc - t], [hc - t, vc - t], [hc - t, vc - y], [hc + t, vc - y], [hc + t, vc - t], [hc + x, vc - t], [hc + x, vc + t], [hc + t, vc + t], [hc + t, vc + y], [hc - t, vc + y], [hc - t, vc + t], [hc - x, vc + t])); }
    case 'mathMinus': { const x = (w * 73490) / 2e5, t = (h * a[0]) / 2e5; return g(box(hc - x, vc - t, 2 * x, 2 * t)); }
    case 'mathMultiply': {
      const th = S(0), an = Math.atan2(h, w), s = Math.sin(an), c = Math.cos(an), k = Math.tan(an), dl = Math.hypot(w, h), lM = dl * 0.48035, xM = (c * lM) / 2, yM = (s * lM) / 2, xA = xM - (s * th) / 2, yA = yM + (c * th) / 2, xB = xM + (s * th) / 2, yB = yM - (c * th) / 2, yC = (hc - xB) * k + yB, fe = (vc - yA) / k;
      return g(pl([xA, yA], [xB, yB], [hc, yC], [w - xB, yB], [w - xA, yA], [w - xA - fe, vc], [w - xA, h - yA], [w - xB, h - yB], [hc, h - yC], [xB, h - yB], [xA, h - yA], [xA + fe, vc]));
    }
    case 'mathDivide': { const t = (h * a[0]) / 2e5, r = (h * a[2]) / 1e5, y = vc - t - (h * a[1]) / 1e5 - r, x = (w * 73490) / 2e5; return g([...oval(hc, y, r, r), ...oval(hc, h - y, r, r), ...box(hc - x, vc - t, 2 * x, 2 * t)]); }
    case 'mathEqual': { const t = (h * a[0]) / 1e5, gp = (h * a[1]) / 2e5, x = (w * 73490) / 2e5; return g([...box(hc - x, vc - gp - t, 2 * x, t), ...box(hc - x, vc + gp, 2 * x, t)]); }
    case 'mathNotEqual': {
      const t = (h * a[0]) / 1e5, gp = (h * a[2]) / 2e5, x = (w * 73490) / 2e5, sl = vc * Math.tan(((a[1] / 60000 - 90) * Math.PI) / 180), b = (Math.hypot(sl, vc) * t) / vc / 2, y1 = vc - gp - t, y2 = vc - gp, y3 = vc + gp, y4 = vc + gp + t, c = (y: number) => hc + sl * (1 - y / vc), L = (y: number): P => [c(y) - b, y], R = (y: number): P => [c(y) + b, y];
      return g(pl([hc - x, y1], L(y1), L(0), R(0), R(y1), [hc + x, y1], [hc + x, y2], R(y2), R(y3), [hc + x, y3], [hc + x, y4], R(y4), R(h), L(h), L(y4), [hc - x, y4], [hc - x, y3], L(y3), L(y2), [hc - x, y2]));
    }
    case 'flowChartInternalStorage': return g(box(0, 0, w, h), [['M', w / 8, 0], ['L', w / 8, h], ['M', 0, h / 8], ['L', w, h / 8]]);
    case 'flowChartDocument': return g(grid([['M', 0, 0], ['L', 21600, 0], ['L', 21600, 17322], ['C', 10800, 17322, 10800, 23922, 0, 20172], ['Z']], w / 21600, h / 21600));
    case 'flowChartMultidocument': return g(grid([['M', 0, 3675], ['L', 1532, 3675], ['L', 1532, 1815], ['L', 2972, 1815], ['L', 2972, 0], ['L', 21600, 0], ['L', 21600, 14392], ['C', 20800, 14392, 20000, 14467, 20000, 14467], ['L', 20000, 16252], ['C', 19298, 16252, 18595, 16352, 18595, 16352], ['L', 18595, 18022], ['C', 9298, 18022, 9298, 23542, 0, 20782], ['Z']], w / 21600, h / 21600), grid([['M', 1532, 3675], ['L', 18595, 3675], ['L', 18595, 16352], ['M', 2972, 1815], ['L', 20000, 1815], ['L', 20000, 14467]], w / 21600, h / 21600));
    case 'flowChartPunchedTape': return g(grid([['M', 0, 2], ['A', 5, 2, 0, 0, 10, 2], ['A', 5, 2, 0, 1, 20, 2], ['L', 20, 18], ['A', 5, 2, 0, 0, 10, 18], ['A', 5, 2, 0, 1, 0, 18], ['Z']], w / 20, h / 20));
    case 'flowChartOnlineStorage': return g(grid([['M', 1, 0], ['L', 6, 0], ['A', 1, 3, 0, 0, 6, 6], ['L', 1, 6], ['A', 1, 3, 0, 1, 1, 0], ['Z']], w / 6, h / 6));
    case 'flowChartOfflineStorage': return g(pl([0, 0], [w, 0], [hc, h]), [['M', w * 0.4, h * 0.8], ['L', w * 0.6, h * 0.8]]);
    case 'flowChartDelay': return g([['M', 0, 0], ['L', hc, 0], ['A', hc, vc, 0, 1, hc, h], ['L', 0, h], ['Z']]);
    case 'flowChartMagneticTape': { const k = Math.SQRT1_2; return g([['M', hc, h], ['A', hc, vc, 1, 1, hc + hc * k, vc + vc * k], ['L', w, vc + vc * k], ['L', w, h], ['Z']]); }
    case 'flowChartMagneticDrum': return g(grid([['M', 1, 0], ['L', 5, 0], ['A', 1, 3, 0, 1, 5, 6], ['L', 1, 6], ['A', 1, 3, 0, 1, 1, 0], ['Z']], w / 6, h / 6), grid([['M', 5, 6], ['A', 1, 3, 0, 1, 5, 0]], w / 6, h / 6));
    case 'flowChartDisplay': return g(grid([['M', 0, 3], ['L', 1, 0], ['L', 5, 0], ['A', 1, 3, 0, 1, 5, 6], ['L', 1, 6], ['Z']], w / 6, h / 6));
    case 'flowChartCollate': return g(pl([0, 0], [w, 0], [hc, vc], [w, h], [0, h], [hc, vc]));
    case 'flowChartSort': return g(pl([0, vc], [hc, 0], [w, vc], [hc, h]), [['M', 0, vc], ['L', w, vc]]);
    case 'flowChartOr': return g(oval(hc, vc, hc, vc), [['M', hc, 0], ['L', hc, h], ['M', 0, vc], ['L', w, vc]]);
    case 'flowChartSummingJunction': { const x = hc * (1 - Math.SQRT1_2), y = vc * (1 - Math.SQRT1_2); return g(oval(hc, vc, hc, vc), [['M', x, y], ['L', w - x, h - y], ['M', w - x, y], ['L', x, h - y]]); }
    case 'irregularSeal1': case 'irregularSeal2': return g(grid(pl(...(prst === 'irregularSeal1' ? SEAL1 : SEAL2)), w / 21600, h / 21600));
    case 'ribbon': { const r = ribbon(w, h, a); return g(r.d, r.inner); }
    case 'ribbon2': { const r = ribbon(w, h, a); return g(map(r.d, false, 0, h), map(r.inner, false, 0, h)); }
    case 'ellipseRibbon': { const r = arcRibbon(w, h, a); return g(r.d, r.inner); }
    case 'ellipseRibbon2': { const r = arcRibbon(w, h, a); return g(map(r.d, false, 0, h), map(r.inner, false, 0, h)); }
    case 'verticalScroll': { const s = scroll(w, h, a[0]); return g(s.d, s.inner); }
    case 'horizontalScroll': { const s = scroll(h, w, a[0]); return g(map(s.d, true), map(s.inner, true)); }
    case 'wave': case 'doubleWave': {
      const n = prst === 'wave' ? 1 : 2, y1 = (h * cl(a[0], 0, n === 1 ? 20000 : 12500)) / 1e5, dy = (y1 * 10) / 3, o = (w * cl(a[1], -10000, 10000)) / 50000, xa = Math.max(0, -o), xb = w - Math.max(0, o), xc = Math.max(0, o), xd = w - Math.max(0, -o), p: Path = [['M', xa, y1]], s = (xb - xa) / n / 3;
      for (let i = 0; i < n; i++) { const x = xa + i * 3 * s; p.push(['C', x + s, y1 - dy, x + 2 * s, y1 + dy, x + 3 * s, y1]); }
      p.push(['L', xd, h - y1]); for (let i = 0; i < n; i++) { const x = xd - i * 3 * s; p.push(['C', x - s, h - y1 + dy, x - 2 * s, h - y1 - dy, i === n - 1 ? xc : x - 3 * s, h - y1]); }
      return g([...p, ['Z']]);
    }
    case 'chord': { const D = Math.PI / 180 / 60000; let s = a[1] - a[0]; if (s <= 0) s += 21600000; const q = (v: number): P => [hc + hc * Math.cos(v * D), vc + vc * Math.sin(v * D)]; return g([['M', ...q(a[0])], ['A', hc, vc, s > 10800000 ? 1 : 0, 1, ...q(a[0] + s)], ['Z']]); }
    case 'sun': {
      const r = (50000 - cl(a[0], 12500, 46875)) / 1e5, p: Path = oval(hc, vc, w * r, h * r);
      for (let i = 0; i < 8; i++) { const t = (i * Math.PI) / 4, c = Math.cos(t), s = Math.sin(t), q = (d: number, n: number): P => [hc + w * (d * c - n * s), vc + h * (d * s + n * c)]; p.push(...pl(q(0.5, 0), q(r * 1.16, r * 0.383), q(r * 1.16, -r * 0.383))); }
      return g(p);
    }
    case 'noSmoking': {
      const t = S(0), rx = Math.max(1, hc - t), ry = Math.max(1, vc - t), k = Math.asin(cl(t / 2 / Math.min(rx, ry), 0, 0.95)), q = (v: number): P => [hc + rx * Math.cos(v), vc + ry * Math.sin(v)], Q = Math.PI / 4;
      const seg = (s: number, e: number): Path => [['M', ...q(s)], ['A', rx, ry, 0, 1, ...q(e)], ['Z']];
      return g([...oval(hc, vc, hc, vc), ...seg(Q + k, Q + Math.PI - k), ...seg(Q + Math.PI + k, Q + 2 * Math.PI - k)]);
    }
    case 'pieWedge': return g([['M', 0, h], ['A', w, h, 0, 1, w, 0], ['L', w, h], ['Z']]);
    case 'funnel': return g([['M', 0, h * 0.2], ['A', hc, h * 0.2, 0, 1, w, h * 0.2], ['L', w * 0.63, h * 0.92], ['A', w * 0.13, h * 0.08, 0, 1, w * 0.37, h * 0.92], ['Z']], oval(hc, h * 0.2, w * 0.44, h * 0.14));
    case 'gear6': case 'gear9': {
      const n = +prst.slice(4), p: P[] = []; for (let i = 0; i < n; i++) for (const [d, r] of [[-0.3, 0.76], [-0.18, 1], [0.18, 1], [0.3, 0.76]]) { const t = ((i + d) / n) * 2 * Math.PI - Math.PI / 2; p.push([hc + hc * r * Math.cos(t), vc + vc * r * Math.sin(t)]); }
      return g(pl(...p));
    }
    case 'nonIsoscelesTrapezoid': return g(pl([ss * 0.25, 0], [w - ss * 0.25, 0], [w, h], [0, h]));
  }
  const m = /^(borderCallout|accentCallout|callout|accentBorderCallout)([123])$/.exec(prst);
  if (m) {
    const line: Path = []; for (let i = 0; i + 1 < a.length; i += 2) line.push([i ? 'L' : 'M', (w * a[i + 1]) / 1e5, (h * a[i]) / 1e5]);
    const x = (w * a[1]) / 1e5; if (/^accent/.test(m[1])) line.push(['M', x, 0], ['L', x, h]);
    return { ...g(box(0, 0, w, h), line), nb: /order/.test(m[1]) ? 0 : 1 };
  }
  return null;
}
