/* Thao tác cấu trúc bài trình chiếu: đổi thứ tự/xóa/chèn nhiều trang mà vẫn giữ phần và liên kết nội bộ;
   nhóm/bỏ nhóm, căn, dàn đều nhiều đối tượng. Không dùng React để kiểm thử được riêng. */
import { ptPxOf, type Layout, type Master, type Para, type Rich, type Run, type Shape, type SlideSize, type SlideT } from './model';
import { richFromPlain, richPrint } from './rich';

/* ---------- phần (section) ---------- */
/** chỉ số trang mở đầu phần của từng trang (-1 = trước phần đầu tiên) */
export function sectionHeads(slides: SlideT[]): number[] {
  let h = -1;
  return slides.map((x, i) => (x.section ? (h = i) : h));
}
type Row = { s: SlideT; sec: string | null; name?: string };
const rowsOf = (slides: SlideT[]): Row[] => { const hs = sectionHeads(slides); return slides.map((s, i) => (hs[i] < 0 ? { s, sec: null } : { s, sec: slides[hs[i]].id, name: slides[hs[i]].section })); };
/** dựng lại dấu mở phần từ phần của từng trang */
function fromRows(rows: Row[]): SlideT[] {
  let prev: string | null = null;
  return rows.map((r) => {
    const head = r.sec !== null && r.sec !== prev;
    if (r.sec !== null) prev = r.sec;
    const name = head ? r.name : undefined;
    if (r.s.section === name) return r.s;
    const { section: _x, ...rest } = r.s;
    return name ? { ...rest, section: name } : rest;
  });
}

/* ---------- liên kết "slide:N" ---------- */
export function mapShapes(list: Shape[], fn: (s: Shape) => Shape): Shape[] {
  let ch = false;
  const out = list.map((s) => { let n = fn(s); if (n.kids) { const k = mapShapes(n.kids, fn); if (k !== n.kids) n = { ...n, kids: k }; } if (n !== s) ch = true; return n; });
  return ch ? out : list;
}
/** đổi liên kết theo số trang: to(n) = số trang mới, null = trang đích đã xóa (bỏ liên kết) */
export function mapLinks(slides: SlideT[], to: (n: number) => number | null): SlideT[] {
  return slides.map((x) => {
    const shapes = mapShapes(x.shapes, (sh) => {
      if (!sh.href?.startsWith('slide:')) return sh;
      const n = to(+sh.href.slice(6));
      if (n === null) return { ...sh, href: undefined };
      return `slide:${n}` === sh.href ? sh : { ...sh, href: `slide:${n}` };
    });
    return shapes === x.shapes ? x : { ...x, shapes };
  });
}
/** sau khi đổi thứ tự/xóa/chèn trang: liên kết nội bộ vẫn trỏ đúng trang cũ */
export function relink(old: SlideT[], next: SlideT[]): SlideT[] {
  if (old.length === next.length && old.every((x, i) => x.id === next[i].id)) return next;
  const at = new Map(next.map((x, i) => [x.id, i + 1]));
  return mapLinks(next, (n) => { const o = old[n - 1]; return (o && at.get(o.id)) ?? null; });
}

/* ---------- di chuyển, xóa trang ---------- */
/** Dời các trang trong set tới trước vị trí `to` (0…độ dài). near: trang đích đang thả cạnh – các trang dời vào phần của trang đó. */
export function moveSlides(slides: SlideT[], set: Set<number>, to: number, near?: number): { slides: SlideT[]; at: number } {
  const rows = rowsOf(slides);
  const ref = near ?? (to > 0 ? to - 1 : 0);
  const { sec, name } = rows[Math.max(0, Math.min(rows.length - 1, ref))];
  const mv = rows.filter((_, i) => set.has(i)).map((r) => ({ ...r, sec, name }));
  const before = rows.filter((_, i) => i < to && !set.has(i)), after = rows.filter((_, i) => i >= to && !set.has(i));
  return { slides: relink(slides, fromRows([...before, ...mv, ...after])), at: before.length };
}
export function removeSlides(slides: SlideT[], set: Set<number>): SlideT[] {
  return relink(slides, fromRows(rowsOf(slides).filter((_, i) => !set.has(i))));
}

/* ---------- hình học đối tượng ---------- */
export type Box = { x: number; y: number; w: number; h: number };
const rad = (d: number) => (d * Math.PI) / 180;
/** khung bao của đối tượng sau khi xoay */
export function outerBox(b: Box & { rot?: number }): Box {
  if (!b.rot) return { x: b.x, y: b.y, w: b.w, h: b.h };
  const c = Math.abs(Math.cos(rad(b.rot))), s = Math.abs(Math.sin(rad(b.rot)));
  const w = b.w * c + b.h * s, h = b.w * s + b.h * c;
  return { x: b.x + (b.w - w) / 2, y: b.y + (b.h - h) / 2, w, h };
}
export function unionBox(list: Box[]): Box {
  const x = Math.min(...list.map((b) => b.x)), y = Math.min(...list.map((b) => b.y));
  return { x, y, w: Math.max(...list.map((b) => b.x + b.w)) - x, h: Math.max(...list.map((b) => b.y + b.h)) - y };
}
/** Đổi cỡ bằng tay nắm (hx, hy ∈ -1/0/1) khi kéo dx, dy; cạnh đối diện đứng yên kể cả khi hình đang xoay */
export function resizeBox(b: Box & { rot?: number }, hx: number, hy: number, dx: number, dy: number, keep: boolean, min = 10): Box {
  const a = rad(b.rot ?? 0), c = Math.cos(a), s = Math.sin(a);
  const lx = dx * c + dy * s, ly = -dx * s + dy * c;
  let w = Math.max(min, b.w + hx * lx), h = Math.max(min, b.h + hy * ly);
  if (keep && hx && hy && b.w > 0 && b.h > 0) { const k = Math.max(w / b.w, h / b.h); w = b.w * k; h = b.h * k; }
  const mx = (hx * (w - b.w)) / 2, my = (hy * (h - b.h)) / 2;
  const cx = b.x + b.w / 2 + mx * c - my * s, cy = b.y + b.h / 2 + mx * s + my * c;
  return { x: Math.round(cx - w / 2), y: Math.round(cy - h / 2), w: Math.round(w), h: Math.round(h) };
}
/** nhóm đổi cỡ: các hình con co giãn theo */
export function scaleKids(sh: Shape, w: number, h: number): Shape {
  if (!sh.kids || !sh.w || !sh.h) return { ...sh, w, h };
  const kx = w / sh.w, ky = h / sh.h;
  if (kx === 1 && ky === 1) return sh;
  return { ...sh, w, h, kids: sh.kids.map((k) => scaleKids({ ...k, x: k.x * kx, y: k.y * ky }, k.w * kx, k.h * ky)) };
}

/* ---------- nhóm / bỏ nhóm ---------- */
export const canGroup = (sh: Shape) => !['table', 'chart'].includes(sh.kind) && !sh.media && !(sh.kind === 'keep' && !sh.kids);
export function groupShapes(items: Shape[], id: string, name: string): Shape {
  const b = unionBox(items.map(outerBox));
  const x = Math.round(b.x), y = Math.round(b.y);
  return { id, kind: 'keep', x, y, w: Math.round(b.w), h: Math.round(b.h), fill: 'transparent', stroke: 'transparent', label: '', name, kids: items.map((s) => ({ ...s, x: s.x - x, y: s.y - y, hidden: undefined })) };
}
/** exact: giữ số lẻ của khung (đường nối luôn giữ số lẻ để đầu đường đúng điểm nối) */
export function ungroupShape(g: Shape, exact = false): Shape[] {
  const a = rad(g.rot ?? 0), c = Math.cos(a), s = Math.sin(a);
  return (g.kids ?? []).map((k) => {
    let dx = k.x + k.w / 2 - g.w / 2, dy = k.y + k.h / 2 - g.h / 2, rot = k.rot ?? 0;
    let { flipH, flipV } = k;
    if (g.flipH) { dx = -dx; rot = -rot; flipH = !flipH || undefined; }
    if (g.flipV) { dy = -dy; rot = -rot; flipV = !flipV || undefined; }
    const cx = g.x + g.w / 2 + dx * c - dy * s, cy = g.y + g.h / 2 + dx * s + dy * c;
    const r = (((rot + (g.rot ?? 0)) % 360) + 360) % 360;
    if (exact || k.kind === 'line') { const f = (v: number) => Math.round(v * 100) / 100; return { ...k, x: f(cx - k.w / 2), y: f(cy - k.h / 2), rot: r || undefined, flipH, flipV }; }
    return { ...k, x: Math.round(cx - k.w / 2), y: Math.round(cy - k.h / 2), w: Math.max(1, Math.round(k.w)), h: Math.max(1, Math.round(k.h)), rot: r || undefined, flipH, flipV };
  });
}

/* ---------- căn, dàn đều ---------- */
export type AlignHow = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom' | 'dh' | 'dv';
/** Trả về vị trí mới theo thứ tự đầu vào. Một đối tượng: căn theo trang chiếu; nhiều đối tượng: theo khung bao chung. */
export function alignBoxes(list: (Box & { rot?: number })[], how: AlignHow, slide: { w: number; h: number }, toSlide: boolean): { x: number; y: number }[] {
  const o = list.map(outerBox);
  const ref = toSlide || list.length < 2 ? { x: 0, y: 0, ...slide } : unionBox(o);
  const out = o.map((b) => ({ x: b.x, y: b.y }));
  if (how === 'dh' || how === 'dv') {
    const p = how === 'dh' ? 'x' : 'y', d = how === 'dh' ? 'w' : 'h';
    const idx = o.map((_, i) => i).sort((a, b) => o[a][p] - o[b][p]);
    const gap = (ref[d] - o.reduce((n, b) => n + b[d], 0)) / (toSlide ? o.length + 1 : Math.max(1, o.length - 1));
    if (o.length < 3 && !toSlide) return list.map((b) => ({ x: b.x, y: b.y }));
    let at = ref[p] + (toSlide ? gap : 0);
    for (const i of idx) { out[i][p] = at; at += o[i][d] + gap; }
  } else o.forEach((b, i) => {
    if (how === 'left') out[i].x = ref.x; else if (how === 'right') out[i].x = ref.x + ref.w - b.w; else if (how === 'center') out[i].x = ref.x + (ref.w - b.w) / 2;
    else if (how === 'top') out[i].y = ref.y; else if (how === 'bottom') out[i].y = ref.y + ref.h - b.h; else out[i].y = ref.y + (ref.h - b.h) / 2;
  });
  return list.map((b, i) => ({ x: Math.round(b.x + out[i].x - o[i].x), y: Math.round(b.y + out[i].y - o[i].y) }));
}

/* ---------- đổi khổ trang chiếu ---------- */
const scaleRich = (r: Rich | undefined, k: number): Rich | undefined => (!r || k === 1 ? r : { ...r, paras: r.paras.map((p) => ({ ...p, sz: Math.round(p.sz * k * 2) / 2, runs: p.runs.map((x) => ({ ...x, sz: Math.round(x.sz * k * 2) / 2 })) })) });
/** Đối tượng co giãn đều hai chiều (không méo) và giữ giữa trang; chữ co theo */
export function fitShape(sh: Shape, k: number, dx: number, dy: number): Shape {
  const n = scaleKids({ ...sh, x: Math.round(sh.x * k + dx), y: Math.round(sh.y * k + dy) }, Math.round(sh.w * k), Math.round(sh.h * k));
  if (k === 1) return n;
  const text = (s: Shape): Shape => ({ ...s, rich: scaleRich(s.rich, k), textSize: s.textSize ? Math.round(s.textSize * k * 2) / 2 : s.textSize, rowH: s.rowH?.map((v) => v * k), kids: s.kids?.map(text) });
  return text(n);
}

/** đổi khổ: chữ cùng cỡ px trên trang nhưng 1 pt ứng với số px khác */
export const repoint = (r: Rich, k: number, ptPx: number): Rich => { const f = (k * r.ptPx) / ptPx; const z = (v: number) => Math.round(v * f * 2) / 2; return { ...r, ptPx, ins: r.ins, paras: r.paras.map((p) => ({ ...p, sz: z(p.sz), runs: p.runs.map((x) => ({ ...x, sz: z(x.sz) })) })) }; };
/** đổi khổ trang chiếu: lay = bố cục và chỗ giữ chỗ (kéo dãn theo trang), hình co giãn đều và nằm giữa.
    fit: bảo đảm mọi nội dung nằm trong trang; không thì phóng tối đa (có thể tràn ra ngoài). */
export function resizeDeck(slides: SlideT[], layouts: Layout[], a: SlideSize, b: SlideSize, fit: boolean): { slides: SlideT[]; layouts: Layout[] } {
  const ky = b.h / a.h, k = fit ? Math.min(1, ky) : Math.max(1, ky), dx = (b.w - a.w * k) / 2, dy = (b.h - a.h * k) / 2;
  const p1 = ptPxOf(b), p0 = ptPxOf(a);
  const rich = (r: Rich | undefined) => r && repoint(r, k, p1);
  const box = <T extends Box>(p: T): T => ({ ...p, y: Math.round(p.y * ky), h: Math.round(p.h * ky) });
  const recs = <T extends object>(m: T | undefined, f: (v: never) => unknown) => (m ? Object.fromEntries(Object.entries(m).map(([x, v]) => [x, f(v as never)])) as T : undefined);
  const shape = (s: Shape): Shape => {
    const n = fitShape({ ...s, rich: undefined, textSize: undefined, kids: undefined }, k, dx, dy);
    const inner = (x: Shape, src: Shape): Shape => ({ ...x, rich: rich(src.rich), textSize: src.textSize ? Math.round(((src.textSize * k * p0) / p1) * 2) / 2 : undefined, ...(src.cellFmt ? { cellFmt: src.cellFmt.map((r) => r.map((c) => (c?.rich ? { ...c, rich: rich(c.rich) } : c))) } : {}), kids: src.kids?.map((c) => inner({ ...c, x: c.x * k, y: c.y * k, w: c.w * k, h: c.h * k }, c)) });
    return inner(n, s);
  };
  return {
    layouts: layouts.map((l) => ({ ...l, ph: l.ph.map((p) => ({ ...box(p), size: Math.round(p.size * k * 2) / 2 })), ...(l.phRich ? { phRich: recs(l.phRich, rich) } : {}), ...(l.deco ? { deco: l.deco.map((d) => { const g = box(d); return scaleKids({ ...d, x: g.x, y: g.y }, d.w, g.h); }) } : {}) })),
    slides: slides.map((x) => ({ ...x, shapes: x.shapes.map(shape), ...(x.phBox ? { phBox: recs(x.phBox, box) } : {}), ...(x.phRich ? { phRich: recs(x.phRich, rich) } : {}) })),
  };
}

/* ---------- đổi bố cục, đổi chủ đề ---------- */
const KEYS = ['title', 'body', 'body2'] as const;
type Fmt = Pick<Run, 'sz' | 'color' | 'font' | 'b' | 'i' | 'u'>;
const FK = ['sz', 'color', 'font', 'b', 'i', 'u'] as const;
const RAWK: Record<(typeof FK)[number], RegExp> = { sz: /\ssz="/, color: /<a:solidFill/, font: /<a:latin/, b: /\sb="/, i: /\si="/, u: /\su="/ };
/** chữ đang theo mẫu cũ thì theo mẫu mới; định dạng đặt riêng giữ nguyên. a/b: định dạng mẫu theo cấp đoạn */
function refmt(r: Rich, a: (lvl: number) => Partial<Fmt> | undefined, b: (lvl: number) => Partial<Fmt> | undefined, para?: (p: Para) => Partial<Para>): Rich {
  return { ...r, paras: r.paras.map((p) => {
    const x = a(p.lvl), y = b(p.lvl); if (!x || !y) return p;
    const f = <T extends Run | Para>(t: T): T => { const n = { ...t }; const raw = 'raw' in t ? t.raw : undefined; for (const k of FK) if (k in x || k in y) if ((t[k] ?? undefined) === (x[k] ?? undefined) && !(raw && RAWK[k].test(raw))) (n as Record<string, unknown>)[k] = y[k]; return n; };
    return { ...f(p), ...para?.(p), runs: p.runs.map(f) };
  }) };
}
export const levelOf = (r: Rich) => (l: number): Para | undefined => r.paras.find((p) => p.lvl === l) ?? r.paras[r.paras.length - 1];
/** chữ đang theo mẫu a thì theo mẫu b: cỡ, màu, phông, căn, thụt lề, dấu đầu dòng theo từng cấp */
export const refollow = (r: Rich, a: Rich, b: Rich): Rich => refmt(r, levelOf(a), levelOf(b), (p) => { const x = levelOf(a)(p.lvl), y = levelOf(b)(p.lvl); return x && y ? { ...(p.algn === x.algn ? { algn: y.algn } : {}), ...(p.marL === x.marL ? { marL: y.marL } : {}), ...(p.indent === x.indent ? { indent: y.indent } : {}), ...(JSON.stringify(p.bu) === JSON.stringify(x.bu) ? { bu: y.bu } : {}), ...(JSON.stringify(p.bef) === JSON.stringify(x.bef) ? { bef: y.bef } : {}) } : {}; });
/** Đổi bố cục của một trang: chữ theo định dạng, vị trí của bố cục mới; chỗ giữ chỗ có chữ mà bố cục mới không có thì ở lại vị trí cũ. */
export function changeLayout(s: SlideT, from: Layout | undefined, to: Layout, ptPx: number, empty: (key: 'title' | 'body' | 'body2') => Rich | undefined): SlideT {
  if (s.layout === to.id) return s;
  const phBox: NonNullable<SlideT['phBox']> = {}, phRich: NonNullable<SlideT['phRich']> = {};
  for (const k of KEYS) {
    const o = from?.ph.find((p) => p.type === k), n = to.ph.find((p) => p.type === k);
    const r0 = s.phRich?.[k];
    if (!s[k].trim()) { if (n && !to.phRich?.[k]) { const e = empty(k); if (e) phRich[k] = e; } continue; }
    if (!n) { const b = s.phBox?.[k] ?? (o && { x: o.x, y: o.y, w: o.w, h: o.h }); if (b) phBox[k] = b; const t = r0 ?? (from?.phRich?.[k] && richFromPlain(from.phRich[k]!, s[k])); if (t) phRich[k] = t; continue; }
    if (!r0) continue;
    const a = from?.phRich?.[k], b = to.phRich?.[k];
    if (a && b) phRich[k] = { ...refollow(r0, a, b), anchor: b.anchor, ins: b.ins, bRaw: b.bRaw };
    else phRich[k] = o ? refmt(r0, () => ({ sz: o.size / ptPx }), () => ({ sz: n.size / ptPx })) : r0;
  }
  const some = (x: object) => (Object.keys(x).length ? x : undefined);
  return { ...s, layout: to.id, phBox: some(phBox), phRich: some(phRich), phRaw: undefined, phOrig: undefined, phBoxO: undefined, phAfter: undefined };
}
/** Đổi chủ đề/màu/phông của Slide Master: chữ đang dùng màu, phông của mẫu cũ đổi theo (kể cả tệp đọc từ PowerPoint) */
export function themeSwap(slides: SlideT[], layouts: Layout[], a: Master, b: Master): { slides: SlideT[]; layouts: Layout[] } {
  const low = (c: string) => c.toLowerCase();
  const swap = (r: Rich, t: boolean): Rich => {
    const c0 = low(t ? a.titleColor : a.textColor), c1 = t ? b.titleColor : b.textColor, f0 = t ? a.titleFont : a.bodyFont, f1 = t ? b.titleFont : b.bodyFont;
    if (c0 === low(c1) && f0 === f1) return r;
    const f = <T extends Run | Para>(x: T): T => ({ ...x, ...(low(x.color) === c0 ? { color: c1 } : {}), ...(x.font === f0 ? { font: f1 } : {}) });
    return { ...r, paras: r.paras.map((p) => ({ ...f(p), runs: p.runs.map(f) })) };
  };
  const all = (m: SlideT['phRich']) => m && (Object.fromEntries(Object.entries(m).map(([k, r]) => [k, swap(r!, k === 'title')])) as SlideT['phRich']);
  const bg = a.bg !== b.bg;
  return {
    layouts: layouts.map((l) => ({ ...l, ...(l.phRich ? { phRich: all(l.phRich) } : {}), ...(bg && l.bgCss ? { bgCss: undefined } : {}) })),
    slides: slides.map((s) => {
      if (!s.phRich) return s;
      const phRich = all(s.phRich)!; const phOrig = s.phOrig && { ...s.phOrig };
      // chữ chưa sửa so với tệp: vẫn coi là chưa sửa (màu, phông kế thừa từ Slide Master vừa đổi)
      if (phOrig) for (const k of KEYS) if (phOrig[k] !== undefined && richPrint(s.phRich[k]) === phOrig[k]) phOrig[k] = richPrint(phRich[k]);
      return { ...s, phRich, ...(phOrig ? { phOrig } : {}) };
    }),
  };
}
/** nhóm lật ngang, lật dọc → các hình con đã đổi chỗ, để vẽ và ghi như hình thường */
export function mirrored(g: Shape): Shape {
  if (!g.kids || (!g.flipH && !g.flipV)) return g;
  return { ...g, flipH: undefined, flipV: undefined, kids: g.kids.map((k) => {
    const n = { ...k }; let r = k.rot ?? 0;
    if (g.flipH) { n.x = g.w - k.x - k.w; n.flipH = !k.flipH || undefined; r = -r; }
    if (g.flipV) { n.y = g.h - k.y - k.h; n.flipV = !k.flipV || undefined; r = -r; }
    n.rot = ((r % 360) + 360) % 360 || undefined; return n;
  }) };
}
