import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { xlsToXlsx } from '../../src/apps/sheet/xls';
import { readXlsx } from '../../src/apps/sheet/xlsx';
import { getValue, type Book } from '../../src/apps/formula';
import { isCfb } from '../../src/apps/ooxml/cfb';

const load = async () => {
  const b = readFileSync(join(__dirname, '../fixtures/legacy/sample.xls'));
  const ab = b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  expect(isCfb(new Uint8Array(ab, 0, 8))).toBe(true);
  const r = await xlsToXlsx(ab);
  return readXlsx(r.xlsx);
};

describe('Mở sổ Excel 97–2003 (.xls)', () => {
  it('đọc trang, chữ, công thức, tên vùng, định dạng (cố định ngăn: kiểm bằng sổ thật)', async () => {
    const x = await load();
    expect(x.book.map((s) => s.name)).toEqual(['Tổng hợp', 'Đơn giá']);
    const s = x.book[0];
    expect(s.cells.A1.v).toBe('BẢNG DỰ TOÁN');
    expect(s.cells.A1.s?.b).toBe(true);
    expect(s.cells.A1.s?.font).toBe('Times New Roman');
    expect(s.cells.A1.s?.color?.toUpperCase()).toBe('#C00000');
    expect(s.cells.A3.s?.fill?.toUpperCase()).toBe('#D9D9D9');
    expect(s.cells.A4.s?.bl).toBe('thin');
    expect(s.merges?.some((m) => m.r0 === 0 && m.c0 === 0 && m.c1 === 3)).toBe(true);
    expect(s.cells.D4.v).toBe("=C4*'Đơn giá'!$B$2");
    expect(s.cells.D14.v).toBe('=SUM(D4:D13)');
    expect(x.names.Tong_cong).toBe("'Tổng hợp'!$D$14");
    const book: Book = { names: x.book.map((q) => q.name), raw: (i, a) => x.book[i]?.cells[a]?.v ?? '', defs: x.names };
    expect(getValue(book, 0, 'D14')).toBe(1250000 * 1.5 * 55);
    expect(getValue(book, 0, 'E4')).toBe('Lớn');
    expect(getValue(book, 0, 'E7')).toBe('Hạng mục 1 - Hạng mục 2');
    expect(getValue(book, 0, 'E9')).toBe(7);
    expect(getValue(book, 0, 'E10')).toBe(1250000 * 1.5 * 55 * 2);
    // giá trị Excel lưu trong tệp khớp kết quả tính
    expect(Number(s.cells.D14.cv)).toBe(1250000 * 1.5 * 55);
  });
});
