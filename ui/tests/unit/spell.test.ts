import { describe, it, expect } from 'vitest';
import { isSyllable, findMisspellings, suggest, placeTone, splitTone } from '../../src/shell/spell';

describe('Chính tả tiếng Việt (luật âm tiết)', () => {
  it('nhận đúng âm tiết hợp lệ', () => {
    for (const w of ['nghiêng', 'khuỷu', 'quốc', 'giường', 'nước', 'xoong', 'ướt', 'gì', 'gìn', 'quyết', 'thuở', 'khỏe', 'hoạch', 'uỷ', 'ủy', 'được', 'anh', 'ăn', 'yêu', 'oanh', 'huých', 'đẹp', 'tổng', 'kết', 'ba', 'pin'])
      expect(isSyllable(w), w).toBe(true);
  });
  it('bắt âm tiết sai', () => {
    for (const w of ['ngià', 'chươg', 'hoăc', 'kông', 'nghư', 'cê', 'ghoa', 'quu', 'bák', 'nhửg', 'tiếnq', 'ngả̃'])
      expect(isSyllable(w), w).toBe(false);
  });
  it('tách và đặt dấu thanh', () => {
    expect(splitTone('tiếng')).toEqual(['tiêng', 1]);
    expect(placeTone('tiêng', 1)).toBe('tiếng'); expect(placeTone('hoa', 2)).toBe('hòa'); expect(placeTone('thuy', 3)).toBe('thủy'); expect(placeTone('nguoi', 2)).toBe('nguòi');
    expect(placeTone('ươt', 1)).toBe('ướt'); expect(placeTone('quôc', 1)).toBe('quốc');
  });
  it('tìm lỗi trong đoạn, bỏ qua số/viết hoa/tiếng Anh/từ điển riêng', () => {
    const miss = findMisspellings('Báo cáo tổng kết 2026 của P.OFFICE: hoàn thành khung giao diện, Microsoft Word, WIFI, chươg trình, ngià.', new Set(['ngià']));
    expect(miss.map((m) => m.word)).toEqual(['chươg']);
  });
  it('gợi ý sửa hợp lý', () => {
    expect(suggest('chươg')).toContain('chương');
    expect(suggest('hoăc')).toContain('hoặc');
    expect(suggest('Ngià').every((x) => /^[A-ZĐ]/.test(x))).toBe(true);
  });
});
