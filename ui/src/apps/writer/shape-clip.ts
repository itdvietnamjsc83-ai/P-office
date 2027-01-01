/* Chép hình vẽ giữa Writer và Sheet, Slide: đổi qua lại giữa phần tử hình của Writer (span.wsh, span.obj-group) và mô hình Shape chung. */
import type { Para, Rich, Run, Shape } from '../slide/model';
import { richHtml } from '../slide/clip-html';
import { plainOf } from '../slide/rich';
import { PT96, packShapes, unpackShapes } from '../slide/shape-carry';
import { patchFill, patchLine, fillNow, lineNow } from '../slide/shape-style';
import { isLineShape } from './shape-ops';
import { DN_OF, shapeHtml, withImg, type Anc, type ReadShape, type Tx, type WS } from './wshape';

const hex = (c: string) => { const m = /rgba?\((\d+), ?(\d+), ?(\d+)/.exec(c); return m ? '#' + [m[1], m[2], m[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('').toUpperCase() : c; };

/** chữ trong hình → Rich, theo định dạng đang hiện */
function richOfTx(t: HTMLElement, tx?: Tx): Rich {
  const paras: Para[] = [];
  const blocks = Array.from(t.querySelectorAll<HTMLElement>('[data-b="p"], [data-b^="h"], [data-b="li"]')).filter((b) => !b.querySelector('[data-b="p"], [data-b^="h"], [data-b="li"]'));
  for (const b of blocks.length ? blocks : [t]) {
    const look = (e: Element) => { const c = getComputedStyle(e); return { sz: Math.round(parseFloat(c.fontSize) * 0.75 * 2) / 2, font: c.fontFamily.split(',')[0].replace(/["']/g, '').trim(), color: hex(c.color), b: +c.fontWeight >= 600 || undefined, i: c.fontStyle === 'italic' || undefined }; };
    const base = look(b), al = getComputedStyle(b).textAlign, runs: Run[] = [], w = document.createTreeWalker(b, NodeFilter.SHOW_ALL);
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      if (n.nodeName === 'BR') { if (n.nextSibling || runs.length) runs.push({ ...base, t: '\n', br: true }); continue; }
      if (n.nodeType !== 3 || !n.nodeValue) continue;
      const e = n.parentElement!, deco = (() => { let q: HTMLElement | null = e, s = ''; while (q && q !== t) { s += ' ' + getComputedStyle(q).textDecorationLine; q = q.parentElement; } return s; })();
      runs.push({ ...look(e), t: n.nodeValue.replace(/\u200b/g, ''), u: /underline/.test(deco) || undefined, strike: /line-through/.test(deco) || undefined });
    }
    while (runs.length && runs[runs.length - 1].br) runs.pop();
    paras.push({ ...base, runs, lvl: 0, algn: al === 'center' ? 'ctr' : al === 'right' || al === 'end' ? 'r' : al === 'justify' ? 'just' : 'l', marL: 0, indent: 0, bu: null, own: true });
  }
  return { paras, anchor: tx?.va ?? 't', ins: [tx?.l ?? 9.6, tx?.t ?? 4.8, tx?.r ?? 9.6, tx?.b ?? 4.8], wrap: true, ptPx: PT96, ...(tx?.vert ? { vert: tx.vert } : {}) };
}
const num = (v: string | undefined) => parseFloat(v ?? '') || 0;
let N = 0;
/** phần tử hình của Writer → Shape; loại không mang theo được (biểu đồ, sơ đồ, hình nhóm chưa tách) → null */
export function shapeOfEl(el: HTMLElement): Shape | null {
  const id = `w${Date.now().toString(36)}${N++}`, at = { id, x: num(el.style.left), y: num(el.style.top) };
  if (el.classList.contains('obj-group')) {
    const kids = (Array.from(el.children) as HTMLElement[]).sort((a, b) => num(a.dataset.z) - num(b.dataset.z)).map(shapeOfEl); if (!kids.length || kids.some((k) => !k)) return null;
    return { ...at, kind: 'rect', w: num(el.style.width), h: num(el.style.height), fill: 'transparent', stroke: 'transparent', kids: kids as Shape[], ...(num(el.dataset.rot) ? { rot: num(el.dataset.rot) } : {}), name: el.dataset.name, ...(el.dataset.alt ? { alt: el.dataset.alt } : {}) };
  }
  if (el.tagName === 'IMG') return { ...at, kind: 'image', w: num(el.style.width) || el.offsetWidth, h: num(el.style.height) || el.offsetHeight, fill: 'transparent', stroke: 'transparent', src: (el as HTMLImageElement).src, ...(num(el.dataset.rot) ? { rot: num(el.dataset.rot) } : {}) };
  if (!el.classList.contains('wsh')) return null;
  let ws: WS; try { ws = withImg(el, JSON.parse(el.dataset.ws ?? '')); } catch { return null; }
  if (ws.k !== 'sp') return null;
  const line = isLineShape(ws), t = el.querySelector<HTMLElement>(':scope > .wsh-tx'), rich = t ? richOfTx(t, ws.tx) : undefined, ln = ws.ln, dn = ln ? DN_OF(ln) : undefined;
  const fill = line || !ws.fill ? ({ kind: 'none' } as const) : ws.fill.kind === 'img' ? { kind: 'img' as const, src: ws.fill.src } : ws.fill;
  return {
    ...at, kind: line ? 'line' : 'rect', w: ws.w, h: ws.h, ...(ws.rot ? { rot: ws.rot } : {}), ...(ws.fh ? { flipH: true } : {}), ...(ws.fv ? { flipV: true } : {}),
    ...(ws.d ? { path: ws.d, prst: 'custom' } : { prst: ws.prst ?? 'rect', ...(ws.adj ? { adj: ws.adj } : {}) }),
    ...(patchFill(fill) as { fill: string }), ...(patchLine(ln ? { c: ln.c, w: ln.w, ...(ln.dash ? { dash: ln.dash } : {}), ...(dn && dn !== 'solid' ? { pd: dn } : {}), ...(ln.head ? { head: ln.head } : {}), ...(ln.tail ? { tail: ln.tail } : {}), ...(ln.cap ? { cap: ln.cap } : {}) } : null) as { stroke: string }),
    ...(ws.sh ? { shadow: ws.sh } : {}), ...(rich ? { rich, text: plainOf(rich) || undefined } : {}), name: el.dataset.name,
  };
}
/** thẻ mang hình cho Sheet, Slide khi vùng chép chỉ gồm các hình (không có chữ bên ngoài) */
export function packRange(r: Range, root: HTMLElement): string {
  const box = r.cloneContents(), out = box.querySelectorAll('.wsh, .obj-group'); if (!out.length) return '';
  out.forEach((e) => e.remove()); if (box.textContent?.trim() || box.querySelector('img, table, .chart')) return '';
  const els = Array.from(root.querySelectorAll<HTMLElement>('.wsh, .obj-group')).filter((e) => !e.parentElement?.closest('.obj-group') && r.intersectsNode(e)), l = els.map(shapeOfEl);
  return l.every((s) => s) ? packShapes(l as Shape[], PT96) : '';
}

const wsOf = (s: Shape): { ws: WS; tx: { html: string; box: null; tx: Tx }[] } => {
  const line = s.kind === 'line', f = fillNow(s), l = lineNow(s), r = s.rich, has = !line && !!r?.paras.some((p) => p.runs.some((x) => x.t));
  const tx: Tx | undefined = has ? { l: r!.ins[0], t: r!.ins[1], r: r!.ins[2], b: r!.ins[3], ...(r!.anchor !== 't' ? { va: r!.anchor } : {}), ...(r!.vert ? { vert: r!.vert } : {}) } : undefined;
  const { pd, ...ln } = l ?? { c: '', w: 0 };
  return {
    ws: {
      k: 'sp', w: s.w, h: s.h, ...(s.path ? { d: s.path, ...(f?.kind === 'none' && !/Z/i.test(s.path) ? { nf: 1 as const } : {}) } : { prst: s.prst ?? 'rect', ...(s.adj?.length ? { adj: s.adj } : {}) }),
      ...(s.rot ? { rot: s.rot } : {}), ...(s.flipH ? { fh: 1 as const } : {}), ...(s.flipV ? { fv: 1 as const } : {}), ...(line ? {} : { fill: f?.kind === 'img' ? { ...f, n: Date.now() } : f }), ln: l ? { ...ln, ...(pd ? { dn: pd } : {}) } : null, ...(s.shadow ? { sh: s.shadow } : {}), ...(tx ? { tx } : {}),
    },
    tx: tx ? [{ html: richHtml(r!), box: null, tx }] : [],
  };
};
/** nhóm hình (một cấp) → hình nhóm của Writer: một phần tử, chữ của từng hình con vẫn là chữ thật */
export function grpOfShape(s: Shape, anc: Anc | null): ReadShape {
  const tx: ReadShape['tx'] = [], flat = (l: Shape[], dx: number, dy: number): WS[] => l.flatMap((k) => {
    if (k.kids) return flat(k.kids, dx + k.x, dy + k.y);
    const at = { x: k.x + dx, y: k.y + dy }; if (k.kind === 'image') return k.src ? [{ k: 'pic' as const, w: k.w, h: k.h, ...at, src: k.src, ...(k.rot ? { rot: k.rot } : {}) }] : [];
    const o = wsOf(k); for (const t of o.tx) tx.push({ ...t, box: [at.x / s.w, at.y / s.h, k.w / s.w, k.h / s.h] }); return [{ ...o.ws, ...at }];
  });
  return { ws: { k: 'grp', w: s.w, h: s.h, cw: s.w, ch: s.h, kids: flat(s.kids ?? [], 0, 0) }, anc, tx };
}
/** hình chép từ Sheet, Slide → phần tử hình của Writer, giữ khoảng cách giữa các hình */
export function shapesInto(html: string): HTMLElement[] {
  const l = unpackShapes(html, PT96); if (!l.length) return [];
  const x0 = Math.min(...l.map((s) => s.x)), y0 = Math.min(...l.map((s) => s.y)), box = document.createElement('div');
  const one = (s: Shape, x: number, y: number, z: number): HTMLElement | null => {
    const anc: Anc = { hr: 'column', x, vr: 'paragraph', y, wrap: 'none', z, cell: 1, dist: [0, 0, 12, 12] };
    if (s.kids) {
      const g = document.createElement('span'); g.className = 'obj-group'; g.contentEditable = 'false';
      s.kids.forEach((k, i) => { const e = one(k, 0, 0, 0); if (!e) return; Object.assign(e.style, { position: 'absolute', left: k.x + 'px', top: k.y + 'px' }); e.dataset.wrap = 'front'; e.dataset.z = String(i + 1); g.appendChild(e); });
      if (!g.children.length) return null;
      Object.assign(g.style, { position: 'absolute', width: s.w + 'px', height: s.h + 'px', left: x + 'px', top: y + 'px', ...(s.rot ? { transform: `rotate(${s.rot}deg)` } : {}) }); g.dataset.wrap = 'front'; g.dataset.anc = JSON.stringify(anc); if (s.rot) g.dataset.rot = String(s.rot); if (s.name) g.dataset.name = s.name; if (s.alt) g.dataset.alt = s.alt;
      return g;
    }
    if (s.kind === 'image') {
      if (!s.src) return null; const i = document.createElement('img'); i.src = s.src; Object.assign(i.style, { width: s.w + 'px', height: s.h + 'px', maxWidth: 'none' }); i.dataset.wrap = 'front'; i.dataset.anc = JSON.stringify(anc); Object.assign(i.style, { position: 'absolute', left: x + 'px', top: y + 'px' }); if (s.rot) { i.dataset.rot = String(s.rot); i.style.transform = `rotate(${s.rot}deg)`; } return i;
    }
    const { ws, tx } = wsOf(s); box.innerHTML = shapeHtml({ ws, anc, tx }); const e = box.firstElementChild as HTMLElement; if (s.name) e.dataset.name = s.name; return e;
  };
  return l.map((s, i) => one(s, s.x - x0, s.y - y0, 251658240 + 1024 * (i + 1))).filter((e): e is HTMLElement => !!e);
}
