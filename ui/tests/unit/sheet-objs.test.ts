import { describe, expect, it } from 'vitest';
import { cowEdit } from '../../src/apps/sheet/cow';
import { shiftSheet } from '../../src/apps/sheet/shift';
import { patchChartRefs } from '../../src/apps/sheet/drawing';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { layoutPages, parseAreas } from '../../src/apps/sheet/print';

const mk = (): SheetData => ({
  name: 'S', cells: { A1: { v: 'x' } }, setup: defaultSetup(),
  pics: [{ id: 'p', x: 100, y: 100, w: 200, h: 96 }],
  charts: [{ spec: { type: 'bar', title: '', cats: [], series: [], w: 300, h: 240 } as never, x: 40 + 96, y: 24 + 240 }],
  slicers: [{ id: 's', f: 'f', x: 10, y: 480, w: 100, h: 100 }],
  ink: [{ tool: 'pen', color: '#000', pts: [[50, 250], [60, 245]] }],
});
const ins = (b: SheetData[], axis: 'row' | 'col', at: number, d: number) => cowEdit(b, (x) => { shiftSheet(x[0], axis, at, d); return x; })[0];

describe('đối tượng đi theo ô', () => {
  it('chèn hàng phía trên: mọi đối tượng dời xuống, không đổi cỡ; xóa lại thì về chỗ cũ', () => {
    const b = [mk()], s = ins(b, 'row', 0, 2);
    expect(s.pics![0]).toMatchObject({ y: 148, h: 96 }); expect(s.charts![0].y).toBe(24 + 288); expect(s.charts![0].spec.h).toBe(240);
    expect(s.slicers![0].y).toBe(528); expect(s.ink![0].pts).toEqual([[50, 298], [60, 293]]);
    const r = ins([s], 'row', 0, -2); expect(r.pics).toEqual(b[0].pics); expect(r.charts).toEqual(b[0].charts); expect(r.ink).toEqual(b[0].ink);
    expect(b[0].pics![0].y).toBe(100); // bản cũ (Hoàn tác) không bị sửa
  });
  it('chèn hàng ở giữa biểu đồ: biểu đồ cao thêm, ảnh thì không; ảnh cố định đứng yên', () => {
    const b = [mk()]; expect(ins(b, 'row', 12, 3).charts![0].spec.h).toBe(240 + 72); expect(ins(b, 'row', 5, 3).pics![0]).toMatchObject({ y: 100, h: 96 });
    b[0].pics![0].place = 'abs'; expect(ins(b, 'row', 0, 3).pics![0].y).toBe(100);
  });
  it('xóa hết hàng dưới biểu đồ: không bẹp', () => { const s = ins([mk()], 'row', 5, -30); expect(s.charts![0].spec.h).toBe(240); expect(s.charts![0].y).toBe(24 + 120); });
  it('đổi độ rộng cột: đối tượng ở cột sau dời theo; ẩn hàng thì đứng yên', () => {
    const b = [mk()], w = cowEdit(b, (x) => { x[0].colW = { 0: 196 }; return x; })[0];
    expect(w.pics![0].x).toBe(200); expect(w.charts![0].x).toBe(40 + 196);
    const h = cowEdit(b, (x) => { x[0].rowH = { 0: 0, 1: 0 }; return x; })[0]; expect(h.pics![0].y).toBe(100);
  });
  it('phần biểu đồ gốc: đổi đúng tham chiếu', () => {
    expect(patchChartRefs(`<c:f>'Dự toán'!$A$2:$A$5</c:f><c:f>S!$B$1</c:f>`, new Map([[`'Dự toán'!$A$2:$A$5`, `'Dự toán'!$A$4:$A$7`]]))).toBe(`<c:f>'Dự toán'!$A$4:$A$7</c:f><c:f>S!$B$1</c:f>`);
  });
});
describe('nhiều vùng in', () => {
  it('đọc danh sách vùng', () => {
    expect(parseAreas(`'a,b'!$A$1:$B$2;C3,D:E`)).toEqual([{ r0: 0, c0: 0, r1: 1, c1: 1 }, { r0: 2, c0: 2, r1: 2, c1: 2 }, { r0: 0, c0: 3, r1: 1048575, c1: 4 }]);
    expect(parseAreas('')).toEqual([]);
  });
  it('mỗi vùng bắt đầu trang mới, cùng tỉ lệ', () => {
    const s = mk(); s.setup.printArea = 'A1:B5,A20:C25'; const l = layoutPages(s);
    expect(l.pages.map((p) => [p.ai, p.rowList[0], p.rowList.length, p.colList.length])).toEqual([[0, 0, 5, 2], [1, 19, 6, 3]]);
  });
});
