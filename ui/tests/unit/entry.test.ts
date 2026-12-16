import { describe, expect, it } from 'vitest';
import { editText, isPercentFmt, parseEntry } from '../../src/apps/sheet/entry';

describe('nhập số như Excel (vùng Việt Nam)', () => {
  it('dấu phẩy thập phân, nhóm nghìn bằng dấu chấm', () => {
    expect(parseEntry('0,25')).toEqual({ v: '0.25' });
    expect(parseEntry(',5')).toEqual({ v: '0.5' });
    expect(parseEntry('-3,5')).toEqual({ v: '-3.5' });
    expect(parseEntry('1.234,5')).toEqual({ v: '1234.5', fmt: 'number2' });
    expect(parseEntry('1.234.567')).toEqual({ v: '1234567', fmt: 'int' });
    expect(parseEntry('0.25')).toEqual({ v: '0.25' }); // dấu chấm kiểu cũ vẫn nhận
    expect(parseEntry('1.5')).toEqual({ v: '1.5' });
    expect(parseEntry('0.125')).toEqual({ v: '0.125' });
    expect(parseEntry('1.250')).toEqual({ v: '1250', fmt: 'int' }); // như số hiển thị trong ô
    expect(parseEntry('007')).toEqual({ v: '7' });
    expect(parseEntry(' 12 ')).toEqual({ v: '12' });
  });
  it('phần trăm, tiền tệ, số âm trong ngoặc, khoa học', () => {
    expect(parseEntry('25%')).toEqual({ v: '0.25', fmt: 'percent0' });
    expect(parseEntry('12,5%')).toEqual({ v: '0.125', fmt: 'percent2' });
    expect(parseEntry('1,1%')).toEqual({ v: '0.011', fmt: 'percent2' });
    expect(parseEntry('1.000 ₫')).toEqual({ v: '1000', fmt: 'currency0' });
    expect(parseEntry('1500đ')).toEqual({ v: '1500', fmt: 'currency0' });
    expect(parseEntry('$12,50')).toEqual({ v: '12.5', fmt: 'c:"$"#,##0.00' });
    expect(parseEntry('(100)')).toEqual({ v: '-100' });
    expect(parseEntry('1,5E+3')).toEqual({ v: '1500', fmt: 'c:0.00E+00' });
  });
  it('ô đã có định dạng: giữ định dạng; ô phần trăm nhập phần trăm tự động', () => {
    expect(parseEntry('25%', 'int')).toEqual({ v: '0.25' });
    expect(parseEntry('10', 'percent2')).toEqual({ v: '0.1' });
    expect(parseEntry('0,1', 'percent0')).toEqual({ v: '0.1' });
    expect(parseEntry('10', 'c:0.0%')).toEqual({ v: '0.1' });
    expect(parseEntry('0,25', 'text')).toEqual({ v: '0,25' });
  });
  it('giờ và ngày giờ thành số sê-ri như Excel', () => {
    expect(parseEntry('13:30')).toEqual({ v: '0.5625', fmt: 'c:h:mm' });
    expect(parseEntry('6:00:30')).toEqual({ v: String(Number(((6 * 3600 + 30) / 86400).toPrecision(15))), fmt: 'c:h:mm:ss' });
    expect(parseEntry('1:30 CH')).toEqual({ v: '0.5625', fmt: 'c:h:mm AM/PM' });
    expect(parseEntry('14/03/2012 13:30')).toEqual({ v: '40982.5625', fmt: 'c:dd/mm/yyyy h:mm' });
    expect(parseEntry('25:00')).toEqual({ v: '25:00' });
    expect(editText('0.5625', 'c:h:mm')).toBe('13:30:00');
    expect(editText('40982.5625', 'c:dd/mm/yyyy h:mm')).toBe('14/03/2012 13:30:00');
    expect(editText('40982', 'date')).toBe('14/03/2012');
  });
  it('chữ thường, công thức, ngày giữ nguyên', () => {
    for (const t of ['abc', '=A1*0.5', "'0,25", '14/03/2012', '1,234,567', 'Hà Nội', '-', '%', '12 34', '1.2.3'])
      expect(parseEntry(t)).toEqual({ v: t });
  });
  it('chữ ở thanh công thức', () => {
    expect(editText('0.25')).toBe('0,25');
    expect(editText('0.25', 'percent0')).toBe('25%');
    expect(editText('0.011', 'percent2')).toBe('1,1%');
    expect(editText('1234.5', 'number2')).toBe('1234,5');
    expect(editText('=A1*0.5')).toBe('=A1*0.5');
    expect(editText('abc')).toBe('abc');
    expect(isPercentFmt('c:"%"0')).toBe(false);
    expect(isPercentFmt('c:0.00%')).toBe(true);
  });
});
