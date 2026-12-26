import { describe, expect, it } from 'vitest';
import { balanceParens } from '../../src/apps/sheet/fedit';

describe('balanceParens – cân ngoặc khi nhận công thức như Excel (S32)', () => {
  const f = (s: string) => balanceParens(s).f;
  it('thêm ngoặc đóng còn thiếu', () => {
    expect(f('=MIN(D2:D13')).toBe('=MIN(D2:D13)');
    expect(f('=SUM(A1,MIN(B1:B3')).toBe('=SUM(A1,MIN(B1:B3))');
    expect(f('=ROUND(A1/3,2 ')).toBe('=ROUND(A1/3,2)');
  });
  it('bỏ ngoặc đóng thừa ở cuối, giữ nguyên khi thừa ở giữa', () => {
    expect(f('=MIN(D2:D13))')).toBe('=MIN(D2:D13)');
    expect(f('=MIN(D2:D13)))')).toBe('=MIN(D2:D13)');
    expect(f('=(A1+B1))*2')).toBe('=(A1+B1))*2');
  });
  it('bỏ qua ngoặc trong chuỗi và tên trang, tự đóng chuỗi', () => {
    expect(f('=IF(A1>1,"a)b"')).toBe('=IF(A1>1,"a)b")');
    expect(f("=SUM('Tháng (2)'!A1:A3")).toBe("=SUM('Tháng (2)'!A1:A3)");
    expect(f('=IF(A1>1,"lớn')).toBe('=IF(A1>1,"lớn")');
  });
  it('công thức đã cân và chữ thường không đổi', () => {
    expect(balanceParens('=SUM(A1:A3)')).toEqual({ f: '=SUM(A1:A3)', fixed: false });
    expect(f('abc (x')).toBe('abc (x');
  });
});
