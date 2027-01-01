/* Đường nối dính vào hình: điểm nối của từng dạng hình, tính đường thẳng/gấp khúc/cong giữa hai điểm,
   và kéo đường nối đi theo khi hình bị dời, đổi cỡ, xoay. Không dùng React để kiểm thử được riêng. */
import type { Glue, Shape, SlideT } from './model';
import { ungroupShape } from './ops';

export type Pt = [number, number];
/** hướng đi ra khỏi hình: 0 phải, 1 xuống, 2 trái, 3 lên */
export type Dir = 0 | 1 | 2 | 3;
/** điểm nối trên trang: tọa độ và hướng ra */
export type Site = { p: Pt; d: Dir };
type Geo = Pick<Shape, 'x' | 'y' | 'w' | 'h' | 'rot' | 'flipH' | 'flipV' | 'prst' | 'adj' | 'path' | 'kind'>;
export type PhBoxes = Record<string, { x: number; y: number; w: number; h: number } | undefined>;

const STEP: Pt[] = [[1, 0], [0, 1], [-1, 0], [0, -1]];
const r2 = (n: number) => Math.round(n * 100) / 100 || 0;
const dist = (a: Pt, b: Pt) => Math.hypot(a[0] - b[0], a[1] - b[1]);
const rotate = ([x, y]: Pt, deg: number): Pt => { const a = (deg * Math.PI) / 180, c = Math.cos(a), s = Math.sin(a); return [x * c - y * s, x * s + y * c]; };

/* ---------- điểm nối của hình ---------- */
const KIND_PRST: Partial<Record<Shape['kind'], string>> = { ellipse: 'ellipse', arrow: 'rightArrow', star: 'star5', triangle: 'triangle' };
type L = [number, number, Dir];
/** điểm nối theo đúng số thứ tự của định dạng PPTX (trên, trái, dưới, phải… ngược chiều kim đồng hồ), tọa độ trong hộp w×h */
function localSites(sh: Geo): L[] {
  const { w, h } = sh, ss = Math.min(w, h), hc = w / 2, vc = h / 2;
  const prst = sh.path ? 'custom' : sh.prst && sh.prst !== 'custom' ? sh.prst : KIND_PRST[sh.kind] ?? 'rect';
  const A = (i: number, d: number) => (ss * (sh.adj?.[i] ?? d)) / 100000;
  const box = (l = 0, t = 0, r = w, b = h, x = hc): L[] => [[x, t, 3], [l, vc, 2], [x, b, 1], [r, vc, 0]];
  const ell = (): L[] => { const k = Math.SQRT1_2 / 2, il = w * (0.5 - k), ir = w * (0.5 + k), it = h * (0.5 - k), ib = h * (0.5 + k); return [[hc, 0, 3], [il, it, 2], [0, vc, 2], [il, ib, 1], [hc, h, 1], [ir, ib, 0], [w, vc, 0], [ir, it, 3]]; };
  /** đa giác đều/ngôi sao: đỉnh trên trước rồi ngược chiều kim đồng hồ */
  const star5 = (): L[] => { const a = (i: number): Pt => { const t = -Math.PI / 2 - (i * 2 * Math.PI) / 5; return [hc + hc * Math.cos(t), vc + vc * Math.sin(t)]; }; const d: Dir[] = [3, 2, 1, 1, 0]; return d.map((k, i) => { const [x, y] = a(i); return [x, y, k]; }); };
  const tip = (dx: number, dy: number): L => [hc + (w * (sh.adj?.[0] ?? dx)) / 100000, vc + (h * (sh.adj?.[1] ?? dy)) / 100000, 1];
  switch (prst) {
    case 'ellipse': case 'donut': case 'noSmoking': case 'smileyFace': case 'flowChartConnector': case 'flowChartOr': case 'flowChartSummingJunction': return ell();
    case 'triangle': { const x = (w * (sh.adj?.[0] ?? 50000)) / 100000; return [[x, 0, 3], [x / 2, vc, 2], [0, h, 1], [x, h, 1], [w, h, 1], [(x + w) / 2, vc, 0]]; }
    case 'rtTriangle': return [[0, 0, 3], [0, vc, 2], [0, h, 1], [hc, h, 1], [w, h, 1], [hc, vc, 0]];
    case 'pentagon': case 'star5': return star5();
    case 'hexagon': { const x = A(0, 25000); return [[w, vc, 0], [w - x, h, 1], [x, h, 1], [0, vc, 2], [x, 0, 3], [w - x, 0, 3]]; }
    case 'octagon': { const x = A(0, 29289); return [[w, x, 0], [w, h - x, 0], [w - x, h, 1], [x, h, 1], [0, h - x, 2], [0, x, 2], [x, 0, 3], [w - x, 0, 3]]; }
    case 'trapezoid': { const x = A(0, 25000) / 2; return box(x, 0, w - x); }
    case 'flowChartManualOperation': return box(w / 10, 0, w * 0.9);
    case 'flowChartMerge': case 'flowChartExtract': return box(w / 4, 0, w * 0.75);
    case 'flowChartManualInput': return box(0, h / 10);
    case 'flowChartDocument': return box(0, 0, w, h * 0.934);
    case 'rightArrow': case 'notchedRightArrow': return box(0, 0, w, h, w - A(1, 50000));
    case 'leftArrow': return box(0, 0, w, h, A(1, 50000));
    case 'upArrow': { const y = A(1, 50000); return [[hc, 0, 3], [0, y, 2], [hc, h, 1], [w, y, 0]]; }
    case 'downArrow': { const y = h - A(1, 50000); return [[hc, 0, 3], [0, y, 2], [hc, h, 1], [w, y, 0]]; }
    case 'homePlate': return box(0, 0, w, h, (w - A(0, 50000)) / 2);
    case 'chevron': { const x = A(0, 50000); return box(x, 0, w, h, w - x); }
    case 'can': { const y = A(0, 25000); return [[hc, y, 3], ...box()]; }
    case 'flowChartMagneticDisk': return [[hc, h / 3, 3], ...box()];
    case 'cube': { const d = A(0, 25000); return [[(d + w) / 2, 0, 3], [(w - d) / 2, d, 3], [0, (d + h) / 2, 2], [(w - d) / 2, h, 1], [w - d, (d + h) / 2, 0], [w, (h - d) / 2, 0]]; }
    case 'cloud': return [[w, vc, 0], [hc, h, 1], [0, vc, 2], [hc, 0, 3]];
    case 'snip1Rect': case 'snip2SameRect': case 'snip2DiagRect': case 'snipRoundRect': case 'round2SameRect': case 'round2DiagRect': return [[w, vc, 0], [hc, h, 1], [0, vc, 2], [hc, 0, 3]];
    case 'wedgeRectCallout': case 'wedgeRoundRectCallout': return [...box(), tip(-20833, 62500)];
    case 'wedgeEllipseCallout': return [...ell(), tip(-20833, 62500)];
    default: return box();
  }
}
const canHold = (sh: Shape) => sh.kind !== 'line' && sh.kind !== 'table' && !sh.path;
const toPage = (g: Geo, x: number, y: number): Pt => {
  const [a, b] = rotate([(g.flipH ? -1 : 1) * (x - g.w / 2), (g.flipV ? -1 : 1) * (y - g.h / 2)], g.rot ?? 0);
  return [g.x + g.w / 2 + a, g.y + g.h / 2 + b];
};
const toLocal = (g: Geo, p: Pt): Pt => {
  const [a, b] = rotate([p[0] - g.x - g.w / 2, p[1] - g.y - g.h / 2], -(g.rot ?? 0));
  return [(g.flipH ? -a : a) + g.w / 2, (g.flipV ? -b : b) + g.h / 2];
};
const dirOnPage = (g: Geo, d: Dir): Dir => {
  const [x, y] = rotate([(g.flipH ? -1 : 1) * STEP[d][0], (g.flipV ? -1 : 1) * STEP[d][1]], g.rot ?? 0);
  return Math.abs(x) >= Math.abs(y) ? (x > 0 ? 0 : 2) : y > 0 ? 1 : 3;
};
/** mọi điểm nối của hình, tọa độ trên trang */
export const sitesOf = (g: Geo): Site[] => localSites(g).map(([x, y, d]) => ({ p: toPage(g, x, y), d: dirOnPage(g, d) }));
/** điểm mà một đầu đường nối đang bám */
export function siteOf(g: Geo, gl: Glue): Site {
  if (gl.u === undefined || gl.v === undefined) { const l = localSites(g); const [x, y, d] = l[gl.idx] ?? l[0]; return { p: toPage(g, x, y), d: dirOnPage(g, d) }; }
  const e = [1 - gl.u, 1 - gl.v, gl.u, gl.v]; const d = e.indexOf(Math.min(...e)) as Dir;
  return { p: toPage(g, gl.u * g.w, gl.v * g.h), d: dirOnPage(g, d) };
}

/* ---------- mọi hình trên trang, kể cả hình trong nhóm (đổi về tọa độ trang) ---------- */
export function flat(list: Shape[]): Shape[] { return list.flatMap((s) => (s.kids ? [s, ...flat(ungroupShape(s, true))] : [s])); }
/** hình có thể nối theo mã: hình, hình trong nhóm, chỗ giữ chỗ */
export function targets(shapes: Shape[], ph: PhBoxes = {}): Map<string, Geo> {
  const m = new Map<string, Geo>();
  for (const [k, b] of Object.entries(ph)) if (b) m.set(k, { ...b, kind: 'text' });
  for (const s of flat(shapes)) if (s.kind !== 'line' && !m.has(s.id)) m.set(s.id, s);
  return m;
}

/* ---------- hình học của đường nối ---------- */
export type LineKind = 'straight' | 'bent' | 'curved';
export const lineKind = (sh: Pick<Shape, 'prst'>): LineKind => (sh.prst?.startsWith('bent') ? 'bent' : sh.prst?.startsWith('curved') ? 'curved' : 'straight');
export const isConn = (sh: Shape) => sh.kind === 'line' && !sh.path;
export function lineEnds(sh: Geo): [Pt, Pt] { return [toPage(sh, 0, 0), toPage(sh, sh.w, sh.h)]; }
type LineGeo = Pick<Shape, 'x' | 'y' | 'w' | 'h' | 'rot' | 'flipH' | 'flipV' | 'prst' | 'adj'>;
/** đoạn thẳng đi ra khỏi hình trước khi rẽ (px) */
const OUT = 18;
/** đường từ a tới b; hướng để trống (đầu tự do) thì chọn hướng cho đường ngắn, gọn nhất */
export function route(kind: LineKind, a: Pt, b: Pt, da?: Dir, db?: Dir, old?: Pick<Shape, 'prst' | 'adj'>): LineGeo {
  if (kind === 'straight') {
    const prst = old && lineKind(old) === 'straight' && old.prst ? old.prst : 'line';
    return { x: r2(Math.min(a[0], b[0])), y: r2(Math.min(a[1], b[1])), w: r2(Math.abs(b[0] - a[0])), h: r2(Math.abs(b[1] - a[1])), rot: undefined, flipH: b[0] < a[0] || undefined, flipV: b[1] < a[1] || undefined, prst, adj: undefined };
  }
  const dx = b[0] - a[0], dy = b[1] - a[1];
  const along = (d: Dir | undefined, sx: number, sy: number): Dir => (d === undefined ? (Math.abs(dx) >= Math.abs(dy) ? (sx > 0 ? 0 : 2) : sy > 0 ? 1 : 3) : d % 2 ? (sy > 0 ? 1 : 3) : sx > 0 ? 0 : 2);
  const d1 = da ?? along(db, dx, dy), d2 = db ?? along(da ?? d1, -dx, -dy);
  const vert = d1 % 2 === 1;
  const un = ([x, y]: Pt): Pt => (vert ? [y, -x] : [x, y]); // bỏ góc xoay 90° của khung
  const [lx, ly] = un([dx, dy]); const fh = lx < -0.005, fv = ly < -0.005;
  const turn = (d: Dir): Pt => { const [x, y] = un(STEP[d]); return [fh ? -x : x, fv ? -y : y]; };
  const s1 = turn(d1)[0], [ex, ey] = turn(d2);
  let w = Math.abs(lx), h = Math.abs(ly);
  let n: number, px: number[] = []; // vị trí các đoạn gấp (px): x1, y2, x3
  if (ex) {
    if (s1 < 0 && ex > 0) { n = 5; px = [-OUT, h < 1 ? -2 * OUT : h / 2, w + OUT]; }
    else if (s1 > 0 && ex < 0 && w < 1 && h >= 1) { n = 5; px = [OUT, h / 2, -OUT]; } // hai điểm thẳng hàng dọc nhưng cùng quay ngang
    else { n = 3; px = [s1 < 0 ? -OUT : ex > 0 ? w + OUT : w / 2]; }
  } else if (s1 > 0 && ey < 0 && w >= 1 && h >= 1) n = 2;
  else { n = 4; px = [s1 < 0 ? -OUT : w < OUT ? w + OUT : w / 2, ey > 0 ? h + OUT : h < 1 ? -OUT : h / 2]; }
  if (px.length && w < 1) w = 1;
  if (px.length > 1 && h < 1) h = 1;
  let adj = px.map((v, i) => Math.round((v / (i === 1 ? h : w)) * 100000));
  const prst = `${kind}Connector${n}`, o = old?.adj?.[0];
  // đoạn giữa người dùng đã kéo lệch thì giữ tỷ lệ khi hình dời
  if (n === 3 && adj[0] === 50000 && old?.prst === prst && o !== undefined && o > 0 && o < 100000) adj = [o];
  const cx = (a[0] + b[0]) / 2, cy = (a[1] + b[1]) / 2;
  return { x: r2(cx - w / 2), y: r2(cy - h / 2), w: r2(w), h: r2(h), rot: vert ? 90 : undefined, flipH: fh || undefined, flipV: fv || undefined, prst, adj: adj.length ? adj : undefined };
}
type End = 'st' | 'end';
const siteFor = (t: Map<string, Geo>, g?: Glue): Site | undefined => { const b = g && t.get(g.id); return b ? siteOf(b, g!) : undefined; };
/** dựng lại đường nối theo các hình đang bám; đầu tự do đứng yên */
export function rerouted(sh: Shape, t: Map<string, Geo>, kind = lineKind(sh)): Shape {
  const [a, b] = lineEnds(sh); const s = siteFor(t, sh.cx?.st), e = siteFor(t, sh.cx?.end);
  return { ...sh, ...route(kind, s?.p ?? a, e?.p ?? b, s?.d, e?.d, sh) };
}
/** đặt một đầu của đường nối tới điểm mới (có bám hình hoặc không) */
export function withEnd(sh: Shape, which: End, p: Pt, glue: Glue | undefined, t: Map<string, Geo>): Partial<Shape> {
  const [a, b] = lineEnds(sh); const cx = { ...sh.cx, [which]: glue };
  const s = siteFor(t, cx.st), e = siteFor(t, cx.end);
  return { ...route(lineKind(sh), s?.p ?? (which === 'st' ? p : a), e?.p ?? (which === 'end' ? p : b), s?.d, e?.d, sh), cx: cx.st || cx.end ? cx : undefined };
}
/** chỗ kéo để dời đoạn giữa của đường gấp khúc/cong ba đoạn */
export const bendAt = (sh: Shape): Pt | null => (/^(bent|curved)Connector3$/.test(sh.prst ?? '') ? toPage(sh, (sh.w * (sh.adj?.[0] ?? 50000)) / 100000, sh.h / 2) : null);
export const bendTo = (sh: Shape, p: Pt): Partial<Shape> => ({ adj: [Math.round((toLocal(sh, p)[0] / Math.max(1, sh.w)) * 100000)] });
/** cặp điểm nối gần nhau nhất của hai hình */
export function bestPair(a: Geo, b: Geo): [number, number] {
  const A = sitesOf(a), B = sitesOf(b); let best: [number, number] = [0, 0], m = Infinity;
  // điểm giữa cạnh gọn hơn điểm chéo (elip, đa giác)
  const side = (g: Geo, s: Site) => (Math.min(Math.abs(s.p[0] - g.x - g.w / 2), Math.abs(s.p[1] - g.y - g.h / 2)) > 1 && !g.rot ? 60 : 0);
  A.forEach((p, i) => B.forEach((q, j) => {
    // hai điểm quay mặt vào nhau thì ưu tiên hơn điểm quay ra ngoài
    const out = (s: Site, o: Site) => (o.p[0] - s.p[0]) * STEP[s.d][0] + (o.p[1] - s.p[1]) * STEP[s.d][1] < 0 ? 40 : 0;
    const v = dist(p.p, q.p) + out(p, q) + out(q, p) + side(a, p) + side(b, q); if (v < m - 0.01) { m = v; best = [i, j]; }
  }));
  return best;
}
/** Nối lại bằng đường ngắn nhất giữa hai hình đang bám */
export function shortest(sh: Shape, t: Map<string, Geo>): Shape {
  const { st, end } = sh.cx ?? {}; const a = st && t.get(st.id), b = end && t.get(end.id); if (!a || !b) return sh;
  const [i, j] = bestPair(a, b);
  return rerouted({ ...sh, adj: undefined, cx: { st: { id: st!.id, idx: i }, end: { id: end!.id, idx: j } } }, t);
}

/* ---------- tìm điểm nối dưới con trỏ ---------- */
export type Hot = { id: string; sites: Site[]; at: number };
/** hình trên cùng nằm dưới (hoặc sát) con trỏ và điểm nối gần nhất của nó */
export function hotAt(shapes: Shape[], ph: PhBoxes, p: Pt, near: number): Hot | null {
  const list: [string, Geo][] = [...Object.entries(ph).flatMap(([k, b]): [string, Geo][] => (b ? [[k, { ...b, kind: 'text' }]] : [])), ...flat(shapes.filter((s) => !s.hidden)).filter((s) => canHold(s) && !s.kids).map((s): [string, Geo] => [s.id, s])];
  for (let i = list.length - 1; i >= 0; i--) {
    const [id, g] = list[i]; const [x, y] = toLocal(g, p);
    if (x < -near || y < -near || x > g.w + near || y > g.h + near) continue;
    const sites = sitesOf(g); let at = 0;
    sites.forEach((s, k) => { if (dist(s.p, p) < dist(sites[at].p, p)) at = k; });
    const inside = x >= 0 && y >= 0 && x <= g.w && y <= g.h;
    if (inside || dist(sites[at].p, p) <= near) return { id, sites, at };
  }
  return null;
}

/* ---------- đường nối đi theo hình ---------- */
const sameGeo = (a: Geo, b: Geo) => a === b || (a.x === b.x && a.y === b.y && a.w === b.w && a.h === b.h && (a.rot ?? 0) === (b.rot ?? 0) && !a.flipH === !b.flipH && !a.flipV === !b.flipV && a.prst === b.prst && String(a.adj ?? '') === String(b.adj ?? ''));
/** so trang trước và sau thao tác: hình dời thì đường nối chạy theo, đường nối bị kéo ra khỏi hình thì rời hình, hình bị xóa thì đường nối ở lại */
export function follow(prev: Shape[], next: Shape[], ph0: PhBoxes = {}, ph1: PhBoxes = {}): Shape[] {
  if (!next.some((s) => s.cx && (s.cx.st || s.cx.end))) return next;
  const T1 = targets(next, ph1); let T0: Map<string, Geo> | null = null; let ch = false;
  const was = new Map(prev.map((s) => [s.id, s]));
  const out = next.map((n) => {
    if (!n.cx || !isConn(n)) return n;
    const has = (g?: Glue) => !!g && (g.id[0] === '#' || T1.has(g.id));
    let cx: Shape['cx'] = n.cx;
    if ((cx.st && !has(cx.st)) || (cx.end && !has(cx.end))) cx = { ...(has(cx.st) ? { st: cx.st } : {}), ...(has(cx.end) ? { end: cx.end } : {}) };
    const o = was.get(n.id); let res = n;
    if (o && o.cx === n.cx) {
      T0 ??= targets(prev, ph0);
      const moved = (g?: Glue) => { const a = g && T0!.get(g.id), b = g && T1.get(g.id); return !!a && !!b && !sameGeo(a, b); };
      if (moved(cx.st) || moved(cx.end)) {
        const [a, b] = lineEnds(n), s = siteFor(T1, cx.st), e = siteFor(T1, cx.end);
        if ((s && dist(s.p, a) > 0.6) || (e && dist(e.p, b) > 0.6)) res = rerouted({ ...n, cx }, T1);
      } else if (!sameGeo(o, n)) {
        const [a0, b0] = lineEnds(o), [a, b] = lineEnds(n); const ds = dist(a0, a) > 0.6, de = dist(b0, b) > 0.6;
        if ((ds && cx.st) || (de && cx.end)) cx = { ...(!ds && cx.st ? { st: cx.st } : {}), ...(!de && cx.end ? { end: cx.end } : {}) };
      }
    }
    if (!cx.st && !cx.end) cx = undefined;
    if (cx !== n.cx) res = { ...res, cx };
    if (res !== n) ch = true;
    return res;
  });
  return ch ? out : next;
}
/** áp cho cả bài sau mỗi thao tác */
export function followAll(old: SlideT[], next: SlideT[], boxes: (s: SlideT) => PhBoxes): SlideT[] {
  if (old === next) return next;
  let ch = false; const by = new Map(old.map((s) => [s.id, s]));
  const out = next.map((n) => {
    const o = by.get(n.id); if (!o || (o.shapes === n.shapes && o.phBox === n.phBox && o.layout === n.layout)) return n;
    const shapes = follow(o.shapes, n.shapes, boxes(o), boxes(n));
    if (shapes === n.shapes) return n; ch = true; return { ...n, shapes };
  });
  return ch ? out : next;
}

/** bản sao của các hình (mã mới): đường nối giữa các hình cùng được chép thì dính vào bản sao, còn lại thành đầu tự do */
export function cloneShapes(list: Shape[], uid: () => string, d: number): Shape[] {
  const map = new Map<string, string>();
  const ids = (l: Shape[]) => l.forEach((s) => { map.set(s.id, uid()); if (s.kids) ids(s.kids); }); ids(list);
  const g = (x?: Glue) => (x && map.has(x.id) ? { ...x, id: map.get(x.id)! } : undefined);
  const one = (s: Shape): Shape => {
    const st = g(s.cx?.st), end = g(s.cx?.end);
    return { ...s, id: map.get(s.id)!, ...(s.cx ? { cx: st || end ? { ...(st ? { st } : {}), ...(end ? { end } : {}) } : undefined } : {}), ...(s.kids ? { kids: s.kids.map(one) } : {}) };
  };
  return list.map(one).map((s) => ({ ...s, x: s.x + d, y: s.y + d }));
}

/** đọc tệp: đổi số hiệu hình trong tệp thành mã hình; đầu nào nằm lệch điểm nối chuẩn thì nhớ đúng chỗ đang nằm */
export function resolveGlue(shapes: Shape[], bySp: Map<string, string>, ph: PhBoxes): Shape[] {
  if (!flat(shapes).some((s) => s.cx)) return shapes;
  const T = targets(shapes, ph); const world = new Map(flat(shapes).map((s) => [s.id, s]));
  const one = (s: Shape): Shape => {
    if (s.kids) return { ...s, kids: s.kids.map(one) };
    if (!s.cx) return s;
    const ends = lineEnds(world.get(s.id) ?? s);
    const fix = (g: Glue | undefined, p: Pt): Glue | undefined => {
      const id = g && bySp.get(g.id.slice(1)); const b = id ? T.get(id) : undefined; if (!g || !id || !b) return g;
      const n = { id, idx: g.idx }; const l = localSites(b); if (l[g.idx] && dist(siteOf(b, n).p, p) <= 2) return n;
      const [x, y] = toLocal(b, p), u = x / (b.w || 1), v = y / (b.h || 1);
      return u >= -0.05 && u <= 1.05 && v >= -0.05 && v <= 1.05 ? { ...n, u: +u.toFixed(5), v: +v.toFixed(5) } : n;
    };
    const st = fix(s.cx.st, ends[0]), end = fix(s.cx.end, ends[1]);
    return { ...s, cx: { ...(st ? { st } : {}), ...(end ? { end } : {}) } };
  };
  return shapes.map(one);
}
