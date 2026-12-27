import { describe, expect, it } from 'vitest';
import { mainSize } from '../../src/shell/android-print';

describe('In trên Android: khổ giấy chọn sẵn', () => {
  it('lấy khổ của đa số trang khi trang ngang xen trang dọc', () => {
    const d: [number, number] = [210, 297];
    expect(mainSize({ wMm: 297, hMm: 210, pages: [1, 2, 3, 4], sizes: [d, d, d, null] })).toEqual(d);
    expect(mainSize({ wMm: 297, hMm: 210, pages: [1, 2, 3], sizes: [null, d, null] })).toEqual([297, 210]);
    expect(mainSize({ wMm: 148, hMm: 210, pages: [1] })).toEqual([148, 210]);
  });
});
