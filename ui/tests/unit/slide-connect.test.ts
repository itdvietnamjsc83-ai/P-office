/* Đường nối dính vào hình: tính đường, đi theo hình, chép dán, ghi và đọc lại PPTX nhiều lượt */
import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { cloneShapes, follow, hotAt, lineEnds, rerouted, route, shortest, sitesOf, targets, withEnd } from '../../src/apps/slide/connect';
import { prstPath } from '../../src/apps/slide/dml';
import { defaultMaster, makeLayouts, newTransition, uid, type Shape, type SlideT } from '../../src/apps/slide/model';
import { groupShapes, ungroupShape } from '../../src/apps/slide/ops';
import { readPptx } from '../../src/apps/slide/pptx-read';
import { writePptx } from '../../src/apps/slide/pptx-write';

const OUT = join(__dirname, '..', 'out'); mkdirSync(OUT, { recursive: true });
const box = (id: string, x: number, y: number, o: Partial<Shape> = {}): Shape => ({ id, kind: 'rect', prst: 'rect', x, y, w: 100, h: 60, fill: '#fbeaf1', stroke: '#9D174D', name: id, ...o });
const line = (id: string, prst: string, o: Partial<Shape> = {}): Shape => ({ id, kind: 'line', prst, x: 0, y: 0, w: 10, h: 10, fill: 'transparent', stroke: '#9D174D', name: id, lineX: { c: '#9D174D', w: 2, tail: 'triangle' }, ...o });
const near = (a: number[], b: number[], d = 0.6) => { a.forEach((v, i) => expect(Math.abs(v - b[i]), `${a} ≠ ${b}`).toBeLessThanOrEqual(d)); };
/** các điểm gấp của đường trên trang (đọc từ đúng đường vẽ ra màn hình) */
const pts = (sh: Shape) => {
  const d = prstPath(sh.prst!, sh.w, sh.h, sh.adj).d; let x = 0, y = 0; const out: number[][] = [];
  for (const m of d.matchAll(/([MLHV])([-\d.]+)(?:,([-\d.]+))?/g)) { if (m[1] === 'H') x = +m[2]; else if (m[1] === 'V') y = +m[2]; else { x = +m[2]; y = +m[3]; } out.push([x, y]); }
  const a = ((sh.rot ?? 0) * Math.PI) / 180;
  return out.map(([px, py]) => { const u = (sh.flipH ? -1 : 1) * (px - sh.w / 2), v = (sh.flipV ? -1 : 1) * (py - sh.h / 2); return [sh.x + sh.w / 2 + u * Math.cos(a) - v * Math.sin(a), sh.y + sh.h / 2 + u * Math.sin(a) + v * Math.cos(a)]; });
};

describe('tính đường nối', () => {
  it('mọi cặp hướng, mọi vị trí tương đối: đường bắt đầu và kết thúc đúng điểm, ra khỏi hình đúng hướng, vào hình từ phía ngoài', () => {
    const step = [[1, 0], [0, 1], [-1, 0], [0, -1]]; let n = 0;
    for (const b of [[300, 200], [300, -200], [-300, 200], [-300, -200], [300, 0], [0, 300], [-300, 0], [0, -300]]) for (let d1 = 0; d1 < 4; d1++) for (let d2 = 0; d2 < 4; d2++) {
      const sh = line('c', 'bentConnector3', route('bent', [500, 500], [500 + b[0], 500 + b[1]], d1 as 0, d2 as 0)); const p = pts(sh); const tag = `${b} ${d1}→${d2} ${sh.prst} ${sh.adj}`;
      near(p[0], [500, 500], 0.8); near(p[p.length - 1], [500 + b[0], 500 + b[1]], 0.8);
      const mv = (i: number, j: number) => [p[j][0] - p[i][0], p[j][1] - p[i][1]]; const len = (v: number[]) => Math.hypot(v[0], v[1]);
      const seg = p.slice(1).map((_, i) => mv(i, i + 1)).filter((v) => len(v) > 1);
      const dot = (v: number[], d: number) => (v[0] * step[d][0] + v[1] * step[d][1]) / len(v);
      expect(dot(seg[0], d1), 'ra ' + tag).toBeGreaterThan(0.99); expect(dot(seg[seg.length - 1], d2), 'vào ' + tag).toBeLessThan(-0.99); n++;
    }
    expect(n).toBe(128);
  });
  it('điểm nối theo xoay, lật; hình thoi, elip, ngôi sao, trụ có đủ điểm nằm trên viền', () => {
    near(sitesOf(box('a', 0, 0, { rot: 90 }))[0].p, [80, 30]); expect(sitesOf(box('a', 0, 0, { rot: 90 }))[0].d).toBe(0);
    near(sitesOf(box('a', 0, 0, { flipH: true }))[1].p, [100, 30]);
    expect(['ellipse', 'triangle', 'hexagon', 'octagon', 'can', 'star5', 'diamond'].map((prst) => sitesOf(box('a', 0, 0, { prst })).length)).toEqual([8, 6, 6, 8, 5, 5, 4]);
    expect(hotAt([box('a', 0, 0), box('b', 50, 0)], {}, [60, 30], 5)).toMatchObject({ id: 'b', at: 1 });
  });
});

describe('đi theo hình', () => {
  const A = box('A', 100, 100), B = box('B', 500, 300);
  const C = shortest(line('C', 'bentConnector3', { cx: { st: { id: 'A', idx: 0 }, end: { id: 'B', idx: 0 } } }), targets([A, B]));
  const ok = (l: Shape[], id = 'C') => { const c = l.find((x) => x.id === id)!; const T = targets(l); const [a, b] = lineEnds(c); if (c.cx?.st) near(a, sitesOf(T.get(c.cx.st.id)!)[c.cx.st.idx].p); if (c.cx?.end) near(b, sitesOf(T.get(c.cx.end.id)!)[c.cx.end.idx].p); return c; };
  it('dời, đổi cỡ, xoay hình: đầu đường vẫn đúng điểm nối; kéo đường ra: rời hình; xóa hình: đường ở lại', () => {
    const s0 = [A, B, C]; ok(s0);
    const s1 = follow(s0, [A, { ...B, x: 50, y: 420 }, C]); expect(ok(s1).cx).toEqual(C.cx);
    const s2 = follow(s1, s1.map((x) => (x.id === 'A' ? { ...x, w: 220, h: 140, rot: 30 } : x))); ok(s2);
    const s3 = follow(s2, s2.map((x) => (x.id === 'C' ? { ...x, x: x.x + 40 } : x))); expect(s3[2].cx).toBeUndefined();
    const s4 = follow(s1, s1.filter((x) => x.id !== 'B')); expect(s4[1].cx).toEqual({ st: C.cx!.st }); expect(s4[1].x).toBe(s1[2].x);
    // không đụng tới hình đang nối thì giữ nguyên đối tượng
    const other = [...s1, box('D', 0, 0)]; expect(follow(s1, other)).toBe(other);
  });
  it('hình trong nhóm: nhóm rồi dời, xoay nhóm, bỏ nhóm; chép cả cụm thì bản sao dính với bản sao', () => {
    const g = groupShapes([A, box('E', 100, 220)], 'G', 'Nhóm 1'); const s0 = follow([A, B, C], [g, B, C]); ok(s0);
    const s1 = follow(s0, [{ ...g, x: 160, y: 40, rot: 20 }, B, s0[2]]); const T = targets(s1); near(lineEnds(s1[2])[0], sitesOf(T.get('A')!)[C.cx!.st!.idx].p);
    const s2 = follow(s1, [...ungroupShape(s1[0]), B, s1[2]]); expect(s2.find((x) => x.id === 'C')!.cx).toEqual(C.cx);
    let k = 0; const cl = cloneShapes([A, B, C], () => 'n' + ++k, 20); expect(cl[2].cx).toEqual({ st: { ...C.cx!.st, id: cl[0].id }, end: { ...C.cx!.end, id: cl[1].id } }); ok(cl, cl[2].id);
    expect(cloneShapes([C], () => 'x', 0)[0].cx).toBeUndefined();
  });
  it('đoạn giữa đã kéo lệch giữ tỷ lệ khi hình dời', () => {
    const c = { ...C, adj: [30000] }; const n = follow([A, B, c], [A, { ...B, x: 540 }, c])[2]; expect(n.prst).toBe('bentConnector3'); expect(n.adj).toEqual([30000]);
  });
});

describe('PPTX', () => {
  const master = defaultMaster, layouts = makeLayouts(master), hf = { date: false, dateAuto: true, dateFixed: '', num: false, footer: false, footerText: '', notOnTitle: true };
  const cxn = async (u: Uint8Array, n = 1) => { const x = await (await JSZip.loadAsync(u)).file(`ppt/slides/slide${n}.xml`)!.async('string'); return { x, l: Array.from(x.matchAll(/<p:cxnSp>[\s\S]*?<\/p:cxnSp>/g)).map((m) => m[0]) }; };
  const nameOf = (x: string, id: string) => new RegExp(`<p:cNvPr[^>]*? id="${id}"[^>]*? name="([^"]*)"`).exec(x)?.[1];
  it('ghi stCxn, endCxn đúng số hiệu; lưu, mở lại nhiều lượt không đổi; dời hình sau khi mở lại đường vẫn theo', async () => {
    const A = box('A', 100, 160), B = box('B', 500, 330, { prst: 'ellipse', kind: 'ellipse' }), G = groupShapes([box('K1', 700, 130), box('K2', 700, 230)], 'G', 'Nhóm');
    const T = targets([A, B, G]);
    const l1 = shortest(line('N1', 'bentConnector3', { cx: { st: { id: 'A', idx: 0 }, end: { id: 'B', idx: 0 } } }), T);
    const l2 = shortest(line('N2', 'curvedConnector3', { cx: { st: { id: 'B', idx: 0 }, end: { id: 'K2', idx: 0 } } }), T);
    const l3 = shortest(line('N3', 'line', { cx: { st: { id: 'title', idx: 0 }, end: { id: 'K1', idx: 0 } } }), targets([A, B, G], { title: { x: 40, y: 20, w: 300, h: 60 } }));
    const l4 = { ...line('N4', 'line'), ...withEnd(line('N4', 'line', { x: 20, y: 500, w: 100, h: 0 }), 'end', [300, 500], undefined, T) } as Shape;
    const s: SlideT = { id: uid(), layout: 'titleOnly', title: 'Sơ đồ', body: '', body2: '', notes: '', shapes: [l1, A, B, G, l2, l3, l4], anims: [], transition: newTransition(), phBox: { title: { x: 40, y: 20, w: 300, h: 60 } } };
    let u = await writePptx({ slides: [s], master, layouts, hf } as Parameters<typeof writePptx>[0]); writeFileSync(join(OUT, 'connect.pptx'), u);
    let first = '';
    for (let i = 0; i < 6; i++) {
      const { x, l } = await cxn(u); expect(x).not.toContain('poid'); expect(l.length).toBe(4);
      const link = l.map((q) => ['stCxn', 'endCxn'].map((k) => { const m = new RegExp(`<a:${k} id="(\\d+)" idx="(\\d+)"/>`).exec(q); return m ? nameOf(x, m[1]) : null; }));
      expect(link).toEqual([['A', 'B'], ['B', 'K2'], [expect.stringContaining('Tiêu đề'), 'K1'], [null, null]]);
      if (!first) first = x; else if (i > 1) expect(x).toBe(first);
      if (i === 1) first = x;
      const f = await readPptx(u); const sh = f.slides[0].shapes; const id = (n: string) => sh.find((q) => q.name === n)!;
      expect(id('N1').cx).toEqual({ st: { id: id('A').id, idx: l1.cx!.st!.idx }, end: { id: id('B').id, idx: l1.cx!.end!.idx } });
      expect(id('N3').cx!.st!.id).toBe('title'); expect(id('N4').h).toBe(0);
      if (i === 5) {
        // sửa sau khi mở lại: dời hình, đổi kiểu đường, nhân bản hình
        const moved = follow(sh, sh.map((q) => (q.name === 'B' ? { ...q, x: q.x - 300 } : q))); const c = moved.find((q) => q.name === 'N1')!; expect(c).not.toEqual(id('N1'));
        const curved = moved.map((q) => (q.name === 'N1' ? rerouted({ ...q, adj: undefined }, targets(moved), 'curved') : q));
        const copy = cloneShapes(curved.filter((q) => ['A', 'B', 'N1'].includes(q.name!)), uid, 20);
        f.slides[0].shapes = [...curved, ...copy, ...cloneShapes(curved.filter((q) => q.kids), uid, 30)];
        const w = await writePptx({ ...f, slides: f.slides } as unknown as Parameters<typeof writePptx>[0]); writeFileSync(join(OUT, 'connect-sua.pptx'), w);
        const g = await readPptx(w); const ns = g.slides[0].shapes.filter((q) => q.name === 'N1'); expect(ns.length).toBe(2);
        for (const n of ns) { expect(n.prst).toMatch(/^curved/); const TT = targets(g.slides[0].shapes); near(lineEnds(n)[0], sitesOf(TT.get(n.cx!.st!.id)!)[n.cx!.st!.idx].p, 1.1); near(lineEnds(n)[1], sitesOf(TT.get(n.cx!.end!.id)!)[n.cx!.end!.idx].p, 1.1); }
        expect(new Set(ns.map((n) => n.cx!.st!.id)).size).toBe(2);
        const all = Array.from((await cxn(w)).x.matchAll(/<p:cNvPr[^>]*? id="(\d+)"/g)).map((m) => m[1]); expect(new Set(all).size).toBe(all.length);
      }
      u = await writePptx({ ...f } as unknown as Parameters<typeof writePptx>[0]);
    }
  });
});
