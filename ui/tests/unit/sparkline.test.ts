// L7 (P2): Sparkline như Excel – chia dữ liệu theo ô vị trí, vẽ Đường/Cột/Thắng-Thua (điểm cao/thấp/âm/đầu/cuối, ô trống,
// trục chung), ghi/đọc XLSX qua x14:sparklineGroups (giữ phần mở rộng khác của extLst), dời theo chèn hàng.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { SPARK_DEFAULT, groupRange, sparkShapes, splitData, type SparkGroup } from '../../src/apps/sheet/sparkline';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { shiftSheet } from '../../src/apps/sheet/shift';

const G = (x: Partial<SparkGroup> = {}): SparkGroup => ({ id: 'spk1', type: 'line', items: [{ r: 1, c: 6, src: 'S!B2:F2' }], colors: { ...SPARK_DEFAULT }, ...x });

describe('Sparkline: chia dữ liệu và vẽ', () => {
  it('splitData như hộp Tạo Sparkline: vị trí dọc ↔ mỗi hàng; ngang ↔ mỗi cột; lỗi khi 2 chiều hoặc lệch kích thước', () => {
    expect(splitData({ r0: 1, c0: 1, r1: 3, c1: 5 }, { r0: 1, c0: 6, r1: 3, c1: 6 })).toEqual([{ r0: 1, r1: 1, c0: 1, c1: 5 }, { r0: 2, r1: 2, c0: 1, c1: 5 }, { r0: 3, r1: 3, c0: 1, c1: 5 }]);
    expect(splitData({ r0: 1, c0: 1, r1: 3, c1: 5 }, { r0: 5, c0: 1, r1: 5, c1: 5 })).toHaveLength(5);
    expect(splitData({ r0: 1, c0: 1, r1: 1, c1: 5 }, { r0: 1, c0: 6, r1: 1, c1: 6 })).toEqual([{ r0: 1, c0: 1, r1: 1, c1: 5 }]);
    expect(splitData({ r0: 1, c0: 1, r1: 3, c1: 5 }, { r0: 1, c0: 6, r1: 2, c1: 7 })).toMatch(/cùng một cột hoặc một hàng/);
    expect(splitData({ r0: 1, c0: 1, r1: 3, c1: 5 }, { r0: 1, c0: 6, r1: 2, c1: 6 })).toMatch(/Kích thước/);
  });
  it('Đường: một đường; ô trống = khoảng trống (2 đoạn), Số không, Nối điểm; điểm cao/thấp/đầu/cuối tô màu riêng', () => {
    const v = [5, 8, null, 9, 2];
    const path = (g: SparkGroup) => (sparkShapes(g, v, 100, 20).find((x) => x.k === 'path') as { d: string }).d;
    expect(path(G()).split('M').length - 1).toBe(2);
    expect(path(G({ empty: 'span' })).split('M').length - 1).toBe(1);
    expect(path(G({ empty: 'zero' })).split('L').length - 1).toBe(4);
    const dots = sparkShapes(G({ high: true, low: true, first: true, last: true }), v, 100, 20).filter((x) => x.k === 'dot') as { fill: string; y: number }[];
    // điểm đầu (5), cao (9), thấp = cuối (2) → 3 chấm, màu theo thứ tự ưu tiên của Excel
    expect(dots.map((d) => d.fill)).toEqual([SPARK_DEFAULT.first, SPARK_DEFAULT.high, SPARK_DEFAULT.low]);
    expect(sparkShapes(G({ markers: true }), v, 100, 20).filter((x) => x.k === 'dot')).toHaveLength(4);
  });
  it('Cột: cột từ 0, điểm âm màu riêng, trục khi có âm; Thắng/Thua: cao bằng nhau, 0 và trống không vẽ', () => {
    const v = [3, -2, 4];
    const cols = sparkShapes(G({ type: 'column', negative: true, axis: true }), v, 90, 30);
    const rects = cols.filter((x) => x.k === 'rect') as { fill: string; h: number }[];
    expect(rects.map((r) => r.fill)).toEqual([SPARK_DEFAULT.series, SPARK_DEFAULT.negative, SPARK_DEFAULT.series]);
    expect(cols.some((x) => x.k === 'axis')).toBe(true);
    const wl = sparkShapes(G({ type: 'stacked' }), [1, -5, 0, null, 7], 100, 20).filter((x) => x.k === 'rect') as { h: number; y: number }[];
    expect(wl).toHaveLength(3);
    expect(new Set(wl.map((r) => r.h)).size).toBe(1);
  });
  it('Trục dọc: Như nhau cho mọi sparkline / Giá trị tùy chỉnh', () => {
    expect(groupRange(G(), [[1, 2], [5, 9]])).toBeUndefined();
    expect(groupRange(G({ minType: 'group', maxType: 'group' }), [[1, 2], [5, 9]])).toEqual({ min: 1, max: 9 });
    expect(groupRange(G({ minType: 'custom', min: 0, maxType: 'custom', max: 20 }), [[1, 2]])).toEqual({ min: 0, max: 20 });
  });
  it('chèn hàng trên dời ô vị trí; xóa ô vị trí bỏ sparkline', () => {
    const s: SheetData = { name: 'S', cells: {}, setup: defaultSetup(), sparks: [G({ items: [{ r: 1, c: 6, src: 'S!B2:F2' }, { r: 2, c: 6, src: 'S!B3:F3' }] })] };
    shiftSheet(s, 'row', 0, 1);
    expect(s.sparks![0].items.map((x) => x.r)).toEqual([2, 3]);
    shiftSheet(s, 'row', 2, -1);
    expect(s.sparks![0].items.map((x) => x.r)).toEqual([2]);
  });
});

describe('Sparkline ↔ XLSX', () => {
  it('ghi x14:sparklineGroups chuẩn, đọc lại đủ thuộc tính; giữ định dạng có điều kiện x14 cùng extLst', async () => {
    const s: SheetData = { name: 'Bán hàng', cells: { B2: { v: '1' }, C2: { v: '3' }, D2: { v: '2' } }, setup: defaultSetup(), sparks: [
      G({ items: [{ r: 1, c: 4, src: "'Bán hàng'!B2:D2" }], high: true, markers: true, empty: 'span', axis: true, minType: 'custom', min: 0, weight: 1.5 }),
      G({ id: 'spk2', type: 'stacked', items: [{ r: 2, c: 4, src: 'B2:D2' }], negative: true }),
    ], cf: [{ r0: 1, c0: 1, r1: 1, c1: 3, type: 'bar', barColor: '#638EC6' }] };
    const buf = await writeXlsx([s]);
    const z = await JSZip.loadAsync(buf);
    const ws = await z.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(ws.match(/<extLst>/g)).toHaveLength(1);
    expect(ws).toContain('<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">');
    expect(ws).toMatch(/<x14:sparklineGroup manualMin="0" lineWeight="1.5" displayEmptyCellsAs="span" markers="1" high="1" displayXAxis="1" minAxisType="custom">/);
    expect(ws).toContain("<xm:f>'Bán hàng'!B2:D2</xm:f><xm:sqref>E2</xm:sqref>");
    expect(ws).toContain("<xm:f>'Bán hàng'!B2:D2</xm:f><xm:sqref>E3</xm:sqref>"); // vùng không có tên trang được thêm tên
    expect(ws).toContain('type="stacked"');
    expect(ws).toContain(`<x14:colorSeries rgb="FF${SPARK_DEFAULT.series.slice(1)}"/>`);
    const back = await readXlsx(buf);
    expect(back.unsupported).not.toContain('Sparkline');
    const g = back.book[0].sparks!;
    expect(g).toHaveLength(2);
    expect(g[0]).toMatchObject({ type: 'line', high: true, markers: true, empty: 'span', axis: true, minType: 'custom', min: 0, weight: 1.5, items: [{ r: 1, c: 4 }] });
    expect(g[0].colors.series).toBe(SPARK_DEFAULT.series);
    expect(g[1]).toMatchObject({ type: 'stacked', negative: true });
    // lưu lại trên gói cũ: không nhân đôi nhóm; bỏ hết sparkline thì gỡ phần mở rộng
    const z2 = await JSZip.loadAsync(await writeXlsx(back.book, { keep: buf }));
    expect((await z2.file('xl/worksheets/sheet1.xml')!.async('string')).match(/<x14:sparklineGroup /g)).toHaveLength(2);
    const b3 = back.book.map((x) => ({ ...x })); delete b3[0].sparks;
    const z3 = await JSZip.loadAsync(await writeXlsx(b3, { keep: buf }));
    expect(await z3.file('xl/worksheets/sheet1.xml')!.async('string')).not.toContain('sparkline');
  });
});
