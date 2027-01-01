// L3 (P2): Tìm mục tiêu (Goal Seek) – dò nghiệm như Excel (≤ 100 lần lặp, sai lệch ≤ 0,001)
import { describe, expect, it } from 'vitest';
import { goalSeek } from '../../src/apps/sheet/goalseek';
import { getValue, type Book } from '../../src/apps/formula';

describe('Goal Seek', () => {
  it('tuyến tính, bậc hai, bắt đầu từ 0', () => {
    expect(goalSeek((x) => x * 0.1, 1000, 150).x).toBeCloseTo(1500, 6);
    const r = goalSeek((x) => x * x, 1, 2);
    expect(r.ok).toBe(true); expect(r.x).toBeCloseTo(Math.SQRT2, 9);
    expect(goalSeek((x) => 3 * x + 7, 0, 22).x).toBeCloseTo(5, 9);
  });
  it('hàm trả góp: tìm lãi suất để khoản trả hằng tháng đạt mục tiêu (công thức thật trong sổ)', () => {
    const cells: Record<string, string> = { B1: '100000000', B2: '0.01', B3: '24', B4: '=B1*B2/(1-(1+B2)^(-B3))' };
    const f = (x: number) => { const api: Book = { names: ['S'], raw: (_s, a) => (a === 'B2' ? String(x) : cells[a] ?? '') }; return getValue(api, 0, 'B4') as number; };
    const r = goalSeek(f, 0.01, 5000000);
    expect(r.ok).toBe(true);
    expect(Math.abs(r.fx - 5000000)).toBeLessThan(0.001);
    expect(r.x).toBeGreaterThan(0.01); expect(r.x).toBeLessThan(0.03);
  });
  it('không có nghiệm thì báo chưa tìm được, giữ giá trị gần nhất', () => {
    const r = goalSeek((x) => x * x + 1, 3, 0);
    expect(r.ok).toBe(false);
    expect(Math.abs(r.x)).toBeLessThan(1);
  });
  it('miền không xác định (căn bậc hai âm) vẫn tìm được', () => {
    const r = goalSeek((x) => (x < 0 ? NaN : Math.sqrt(x)), 4, 5);
    expect(r.ok).toBe(true); expect(r.x).toBeCloseTo(25, 6);
  });
});
