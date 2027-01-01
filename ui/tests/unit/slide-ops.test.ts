import { describe, expect, it } from 'vitest';
import { alignBoxes, groupShapes, moveSlides, outerBox, relink, removeSlides, resizeBox, scaleKids, sectionHeads, ungroupShape } from '../../src/apps/slide/ops';
import type { Shape, SlideT } from '../../src/apps/slide/model';
const sh = (id: string, p: Partial<Shape> = {}): Shape => ({ id, kind: 'rect', x: 0, y: 0, w: 100, h: 50, fill: '#fff', stroke: '#000', ...p });
const deck = (n: number, sec: Record<number, string> = {}, link: Record<number, number> = {}): SlideT[] => Array.from({ length: n }, (_, i) => ({ id: 's' + (i + 1), layout: 'content', title: '', body: '', body2: '', notes: '', shapes: link[i + 1] ? [sh('l', { href: 'slide:' + link[i + 1] })] : [], anims: [], transition: {} as never, ...(sec[i + 1] ? { section: sec[i + 1] } : {}) }));
const ids = (x: SlideT[]) => x.map((s) => s.id.slice(1)).join(',');
const secs = (x: SlideT[]) => x.map((s) => s.section ?? '').join('|');
describe('đổi thứ tự trang chiếu', () => {
  it('dời nhiều trang không liền nhau, liên kết vẫn đúng trang', () => {
    const r = moveSlides(deck(8, {}, { 1: 7, 5: 2 }), new Set([1, 6]), 4);
    expect(ids(r.slides)).toBe('1,3,4,2,7,5,6,8'); expect(r.at).toBe(3);
    expect(r.slides[0].shapes[0].href).toBe('slide:5'); expect(r.slides[5].shapes[0].href).toBe('slide:4');
  });
  it('dời trang mở đầu phần: tên phần ở lại', () => {
    const r = moveSlides(deck(6, { 1: 'A', 3: 'B' }), new Set([2]), 1, 0);
    expect(ids(r.slides)).toBe('1,3,2,4,5,6'); expect(secs(r.slides)).toBe('A|||B||');
    const q = moveSlides(deck(6, { 1: 'A', 3: 'B' }), new Set([0]), 6, 5);
    expect(ids(q.slides)).toBe('2,3,4,5,6,1'); expect(secs(q.slides)).toBe('A|B||||');
  });
  it('xóa trang: bỏ liên kết tới trang đã xóa, giữ tên phần', () => {
    const r = removeSlides(deck(6, { 1: 'A', 3: 'B' }, { 1: 3, 2: 6 }), new Set([2]));
    expect(secs(r)).toBe('A||B||'); expect(r[0].shapes[0].href).toBeUndefined(); expect(r[1].shapes[0].href).toBe('slide:5');
    expect(sectionHeads(r)).toEqual([0, 0, 2, 2, 2]);
  });
  it('chèn trang', () => { const d = deck(3, {}, { 1: 3 }); const n = [d[0], { ...d[1], id: 'x' }, d[1], d[2]]; expect(relink(d, n)[0].shapes[0].href).toBe('slide:4'); });
});
describe('đối tượng', () => {
  it('nhóm rồi bỏ nhóm trả lại đúng chỗ, kể cả khi nhóm đã xoay', () => {
    const a = sh('a', { x: 10, y: 20 }), b = sh('b', { x: 200, y: 100, rot: 90 });
    const g = groupShapes([a, b], 'g', 'Nhóm');
    expect([g.x, g.y]).toEqual([10, 20]);
    const u = ungroupShape(g); expect(u.map((k) => [k.x, k.y, k.w, k.h, k.rot])).toEqual([[10, 20, 100, 50, undefined], [200, 100, 100, 50, 90]]);
    const r = ungroupShape({ ...g, rot: 180 }); expect(r[0].rot).toBe(180); expect(r[0].x).toBe(g.x + g.w - 100);
    expect(scaleKids(g, g.w * 2, g.h).kids![1].x).toBe((200 - 10) * 2);
  });
  it('căn và dàn đều', () => {
    const l = [sh('a', { x: 0 }), sh('b', { x: 120, y: 40 }), sh('c', { x: 400, y: 90 })];
    expect(alignBoxes(l, 'dh', { w: 960, h: 540 }, false).map((p) => p.x)).toEqual([0, 200, 400]);
    expect(alignBoxes(l, 'top', { w: 960, h: 540 }, false).map((p) => p.y)).toEqual([0, 0, 0]);
    expect(alignBoxes([l[1]], 'center', { w: 960, h: 540 }, false)[0].x).toBe(430);
  });
  it('đổi cỡ bằng tay nắm trái trên: góc phải dưới đứng yên; hình xoay 90°', () => {
    expect(resizeBox({ x: 100, y: 100, w: 200, h: 100 }, -1, -1, -20, -10, false)).toEqual({ x: 80, y: 90, w: 220, h: 110 });
    const b = { x: 100, y: 100, w: 200, h: 100, rot: 90 }; const n = resizeBox(b, 1, 0, 0, 40, false);
    expect(n.w).toBe(240); expect(Math.round(outerBox({ ...n, rot: 90 }).y)).toBe(Math.round(outerBox(b).y));
    expect(resizeBox({ x: 0, y: 0, w: 200, h: 100 }, 1, 1, 100, 0, true)).toEqual({ x: 0, y: 0, w: 300, h: 150 });
  });
});
