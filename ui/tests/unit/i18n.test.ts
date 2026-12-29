/* Giao diện tiếng Anh: mọi chữ tiếng Việt trong mã giao diện phải có bản dịch ở src/i18n/en.json, hoặc nằm trong i18n-skip.json khi là nội dung tài liệu
   (dữ liệu mẫu, chữ chèn vào văn bản). Thêm chữ mới: thêm một dòng "chữ gốc":"bản dịch" vào phần s của en.json. */
import { afterAll, describe, expect, it } from 'vitest';
import { forceLang, setDict, t, tKids } from '../../src/i18n/core';
import en from '../../src/i18n/en.json';
import skip from './i18n-skip.json';
// @ts-expect-error tệp .mjs không có kiểu
import { extract } from '../../scripts/i18n-extract.mjs';

const all = { ...en.j, ...en.s } as Record<string, string>;
const holes = (s: string) => (s.match(/\{\d\}/g) ?? []).sort().join();
describe('giao diện tiếng Anh', () => {
  setDict(en); afterAll(() => forceLang('vi'));
  it('mọi chữ tiếng Việt của giao diện đều có bản dịch', () => {
    const miss = [...(extract(process.cwd()) as Map<string, { vi: boolean; at: string }>)].filter(([k, v]) => v.vi && !(k in all) && !(skip as string[]).includes(k)).map(([k, v]) => `${v.at}  ${k}`);
    expect(miss).toEqual([]);
  });
  it('bản dịch giữ đủ biến', () => { expect(Object.entries(all).filter(([k, v]) => holes(k) !== holes(v)).map(([k]) => k)).toEqual([]); });
  it('câu ghép, câu có biến, chữ của người dùng', () => {
    forceLang('en');
    expect(t('Dán (Ctrl+V)')).toBe('Paste (Ctrl+V)');
    expect(t('Màu chữ – tùy chọn')).toBe('Font Color – options');
    expect(t('Đã tạo kiểu “Tổng”.')).toContain('“Tổng”');
    expect(t('Báo cáo của phòng kỹ thuật tháng ba')).toBe('Báo cáo của phòng kỹ thuật tháng ba');
    expect(tKids(['x', 1])).toEqual(['x', 1]);
  });
  it('chuỗi dài không làm chậm', () => {
    forceLang('en'); const s = 'Nội dung văn bản có dấu, nhiều phần: một; hai (ba) – bốn · '.repeat(9), t0 = performance.now();
    for (let i = 0; i < 500; i++) t(s + i);
    expect(performance.now() - t0).toBeLessThan(3000);
  });
});
