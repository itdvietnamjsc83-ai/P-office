import { describe, expect, it } from 'vitest';
import { shiftRefs, shiftRefText, shiftSpan } from '../../src/apps/formula';

const S = 'Trang 1';
const ins = (f: string, at: number, n = 1, axis: 'row' | 'col' = 'row', home = S) => shiftRefs(f, home, { sheet: S, axis, at, delta: n });
const del = (f: string, at: number, n = 1, axis: 'row' | 'col' = 'row', home = S) => shiftRefs(f, home, { sheet: S, axis, at, delta: -n });

describe('Điều chỉnh tham chiếu khi chèn/xóa (như Excel)', () => {
  it('shiftSpan: chèn/xóa giữa vùng', () => {
    expect(shiftSpan(2, 9, 5, 2, 100)).toEqual([2, 11]);
    expect(shiftSpan(2, 9, 2, 2, 100)).toEqual([4, 11]);
    expect(shiftSpan(2, 9, 10, 2, 100)).toEqual([2, 9]);
    expect(shiftSpan(2, 9, 0, -2, 100)).toEqual([0, 7]);
    expect(shiftSpan(2, 9, 9, -1, 100)).toEqual([2, 8]);
    expect(shiftSpan(2, 9, 1, -3, 100)).toEqual([1, 6]);
    expect(shiftSpan(2, 3, 2, -2, 100)).toBeNull();
  });
  it('chèn hàng: ô, vùng, tuyệt đối, cả cột, cả hàng', () => {
    expect(ins('=A1+B5*$C$7', 2)).toBe('=A1+B6*$C$8');
    expect(ins('=SUM(A1:A10)', 4, 3)).toBe('=SUM(A1:A13)');
    expect(ins('=SUM(A:A)+SUM(3:5)', 3)).toBe('=SUM(A:A)+SUM(3:6)');
    expect(ins('=LOG10(A5)&"B5"', 0)).toBe('=LOG10(A6)&"B5"');
    expect(ins('=SUM(Bang1[Q1])+Q1', 0)).toBe('=SUM(Bang1[Q1])+Q2');
    expect(ins('=Thanh_tien_Q1+A2', 0)).toBe('=Thanh_tien_Q1+A3');
  });
  it('xóa hàng: #REF! và co vùng', () => {
    expect(del('=A3+A4', 2)).toBe('=#REF!+A3');
    expect(del('=SUM(A1:A10)', 9)).toBe('=SUM(A1:A9)');
    expect(del('=SUM(A3:A4)', 2, 2)).toBe('=SUM(#REF!)');
    expect(del('=SUM(A3:A10)', 0, 4)).toBe('=SUM(A1:A6)');
  });
  it('chèn/xóa cột', () => {
    expect(ins('=B1+$D$2+SUM(A:C)', 1, 2, 'col')).toBe('=D1+$F$2+SUM(A:E)');
    expect(del('=B1+C1', 1, 1, 'col')).toBe('=#REF!+B1');
  });
  it('tham chiếu sang trang khác', () => {
    expect(ins("='Trang 1'!A5+A5", 0, 1, 'row', 'Trang 2')).toBe("='Trang 1'!A6+A5");
    expect(ins('=Khac!A5+A5', 0)).toBe('=Khac!A5+A6');
    expect(del("='Trang 1'!A1", 0, 1, 'row', 'Trang 2')).toBe("='Trang 1'!#REF!");
    expect(shiftRefText("'Trang 1'!$D$2:$D$13", '', { sheet: S, axis: 'row', at: 0, delta: 1 })).toBe("'Trang 1'!$D$3:$D$14");
  });
  it('dịch một phần (Chèn ô… dịch xuống ở cột B:C)', () => {
    const op = { sheet: S, axis: 'row' as const, at: 1, delta: 1, band: [1, 2] as [number, number] };
    expect(shiftRefs('=B2+C9+A5+SUM(B1:C4)+SUM(A1:D4)', S, op)).toBe('=B3+C10+A5+SUM(B1:C5)+SUM(A1:D4)');
  });
});
