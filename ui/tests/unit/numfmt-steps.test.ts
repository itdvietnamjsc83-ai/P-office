import { describe, expect, it } from 'vitest';
import { fixDec, formatDateCode, stepDecimals } from '../../src/apps/numfmt';
import { fromSerial, toSerial } from '../../src/apps/formula';
import { cfValue } from '../../src/apps/sheet/cf';

describe('số chữ số thập phân', () => {
  it.each([[1.005, 2, '1.01'], [0.1, 20, '0.10000000000000000000'], [2.5, 0, '3'], [1234567.891, 2, '1234567.89'], [0, 2, '0.00'], [0.000001, 3, '0.000'], [0.0005, 3, '0.001'], [99.995, 2, '100.00'], [1e15, 2, '1000000000000000.00'], [1.45, 1, '1.5'], [8.325, 2, '8.33'], [1e-7, 9, '0.000000100'], [123456789012.345, 3, '123456789012.345']])('%s, %i', (x, n, w) => expect(fixDec(x, n)).toBe(w));
  it('tăng, giảm số lẻ trong mã tùy chỉnh', () => {
    expect(stepDecimals('#,##0.00', -1)).toBe('#,##0.0'); expect(stepDecimals('#,##0.0', -1)).toBe('#,##0'); expect(stepDecimals('0', 1)).toBe('0.0'); expect(stepDecimals('#,##0,', 1)).toBe('#,##0.0,');
    expect(stepDecimals('_-* #,##0.00 "₫"_-;-* #,##0.00 "₫"_-;_-* "-"?? "₫"_-;_-@_-', 1)).toBe('_-* #,##0.000 "₫"_-;-* #,##0.000 "₫"_-;_-* "-"??.0 "₫"_-;_-@_-'.replace('??.0', '??.0')); expect(stepDecimals('dd/mm/yyyy', 1)).toBe('dd/mm/yyyy');
  });
  it('ngày đầu năm 1900 như Excel', () => {
    expect([0, 1, 59, 60, 61].map((v) => formatDateCode(v, 'dd/mm/yyyy'))).toEqual(['00/01/1900', '01/01/1900', '28/02/1900', '29/02/1900', '01/03/1900']); expect(toSerial(1900, 1, 1)).toBe(1); expect(toSerial(2024, 12, 31)).toBe(45657); expect(fromSerial(1).toISOString().slice(0, 10)).toBe('1900-01-01');
  });
  it('giá trị trong quy tắc định dạng có điều kiện', () => { expect(cfValue('80%')).toBe(0.8); expect(cfValue('31/12/2024')).toBe(45657); expect(cfValue('1.500,5')).toBe(1500.5); expect(cfValue('Đạt')).toBe('Đạt'); });
});
