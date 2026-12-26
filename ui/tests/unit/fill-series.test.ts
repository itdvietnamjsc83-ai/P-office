import { describe, expect, it } from 'vitest';
import { delBefore, mapSheetRefs, normalizeFormula, parseDate, shiftRefs, shiftSpan } from '../../src/apps/formula';
import { fillSeries } from '../../src/apps/sheet/fill';
import { deleteSheetRefs, mapDefs } from '../../src/apps/sheet/shift';
import type { SheetData } from '../../src/apps/sheet/model';

describe('chuỗi điền như Excel', () => {
  it.each<[string[], number, string[], boolean?]>([
    [['1', '2'], 3, ['3', '4', '5']], [['5'], 2, ['5', '5']], [['1', '3', '5'], 2, ['7', '9']], [['10', '20'], 2, ['0', '-10'], true],
    [['NV001'], 3, ['NV002', 'NV003', 'NV004']], [['NV099'], 2, ['NV100', 'NV101']], [["'0901"], 1, ["'0902"]], [['Quý 1', 'Quý 3'], 2, ['Quý 5', 'Quý 7']], [['1 tháng'], 2, ['2 tháng', '3 tháng']],
    [['31/12/2025'], 2, ['01/01/2026', '02/01/2026']], [['31/01/2025', '28/02/2025'], 2, ['31/03/2025', '30/04/2025']], [['15/01/2025', '15/02/2025'], 1, ['15/03/2025']], [['01/01/2024', '01/01/2025'], 1, ['01/01/2026']],
    [['Thứ Bảy'], 2, ['Chủ Nhật', 'Thứ Hai']], [['a', 'b'], 3, ['a', 'b', 'a']], [['x', 'Bài 1'], 4, ['x', 'Bài 2', 'x', 'Bài 3']], [['3', '4'], 2, ['2', '1'], true], [['NV005'], 2, ['NV004', 'NV003'], true],
  ])('%j +%i', (src, n, want, back) => { expect(fillSeries(src, n, back)).toEqual(want); });
  it('ngày lưu dạng số sê-ri', () => { expect(fillSeries(['46022'], 2, false, () => true)).toEqual(['46023', '46024']); });
});
describe('công thức gõ kiểu Việt Nam', () => {
  it.each([['=if(a1>1,5;"a;1,5";0,25)', '=IF(A1>1.5,"a;1,5",0.25)'], ['=A1*1,5', '=A1*1.5'], ['=ROUND(A1,2)*1,5', '=ROUND(A1,2)*1.5'], ['=SUM(1,5)', '=SUM(1,5)'], ['=SUM({1;2;3})', '=SUM({1;2;3})'], ["=VLOOKUP(A1;'T;1'!A:B;2;0)", "=VLOOKUP(A1,'T;1'!A:B,2,0)"]])('%s', (a, b) => expect(normalizeFormula(a)).toBe(b));
  it('ngày không có thật là chữ', () => { expect(parseDate('30/02/2025')).toBeNull(); expect(parseDate('29/02/2024')).not.toBeNull(); expect(parseDate('31/04/2025')).toBeNull(); });
});
describe('xóa các hàng không liền nhau', () => {
  const op = { sheet: 'S', axis: 'row' as const, at: 4, delta: -3, del: [4, 9, 14] };
  it('tham chiếu dời đúng', () => {
    expect(delBefore([4, 9, 14], 10)).toBe(2); expect(shiftSpan(4, 4, 4, -3, 99, [4, 9, 14])).toBeNull();
    expect(shiftRefs('=A4+A6+A20', 'S', op)).toBe('=A4+A5+A17'); expect(shiftRefs('=SUM(A5:A15)', 'S', op)).toBe('=SUM(A5:A12)'); expect(shiftRefs('=A10', 'S', op)).toBe('=#REF!'); expect(shiftRefs('=S!B$11', 'K', op)).toBe('=S!B$9');
  });
});
describe('đổi tên, xóa trang tính', () => {
  const ren = (f: string) => mapSheetRefs(f, (n) => n.map((x) => (x === 'Quý 3' ? "Quý 'ba'" : x === 'T1' ? 'Tổng hợp' : x)));
  it.each([["='Quý 3'!B2*2", "='Quý ''ba'''!B2*2"], ["=T1!A1+T10!A1", "='Tổng hợp'!A1+T10!A1"], ["=SUM('Quý 1:Quý 3'!$A$1:B2)", "=SUM('Quý 1:Quý ''ba'''!$A$1:B2)"], ['=SUM(T1:T4!A1)', "=SUM('Tổng hợp:T4'!A1)"], ['="T1!A1"&#REF!A1', '="T1!A1"&#REF!A1']])('%s', (a, b) => expect(ren(a)).toBe(b));
  it('xóa trang: #REF!, dãy trang co lại', () => {
    const S = (name: string, v = '') => ({ name, cells: v ? { A1: { v } } : {}, setup: {} }) as never;
    const book = [S('A'), S('B'), S('C'), S('K', '=SUM(A:C!A1)+B!A1')] as SheetData[], b = structuredClone(book); deleteSheetRefs(book, b, new Set([0, 1])); expect(b[3].cells.A1.v).toBe("=SUM('C'!A1)+#REF!");
    expect(mapDefs({ X: 'B!$A$1', Y: 'C!$A$1' }, book, { gone: new Set([1]) })).toEqual({ X: '#REF!', Y: 'C!$A$1' });
  });
});
