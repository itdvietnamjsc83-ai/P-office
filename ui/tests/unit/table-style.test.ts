import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import JSZip from 'jszip';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { addr } from '../../src/apps/formula';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { TABLE_STYLE_NAMES, autoExpand, bakeTableStyle, nextTableName, tableAt, tableCellStyle, tableNameError, tableStyleLabel, tablesOf } from '../../src/apps/sheet/table-style';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const sheet = (name: string): SheetData => ({ name, cells: {}, setup: defaultSetup() });

describe('Kiểu bảng (Định dạng như bảng) như Excel', () => {
  it('đủ 60 kiểu Nhạt/Trung bình/Đậm và tên tiếng Việt', () => {
    expect(TABLE_STYLE_NAMES.filter((n) => n.startsWith('TableStyleLight'))).toHaveLength(21);
    expect(TABLE_STYLE_NAMES.filter((n) => n.startsWith('TableStyleMedium'))).toHaveLength(28);
    expect(TABLE_STYLE_NAMES.filter((n) => n.startsWith('TableStyleDark'))).toHaveLength(11);
    expect(tableStyleLabel('TableStyleMedium2')).toBe('Kiểu bảng Trung bình 2');
    expect(tableStyleLabel('')).toBe('Không có');
  });
  it('Trung bình 2 (mặc định): tiêu đề nền màu nhấn 1 chữ trắng đậm, dải hàng nhạt, hàng tổng viền đôi', () => {
    const t = { r0: 0, c0: 0, r1: 5, c1: 2, total: true };
    expect(tableCellStyle(t, 0, 1)).toMatchObject({ fill: '#4472C4', color: '#FFFFFF', b: true });
    const band1 = tableCellStyle(t, 1, 1)!, band2 = tableCellStyle(t, 2, 1)!;
    expect(band1.fill).toMatch(/^#D[9A]E[1-3]F[23]$/); // màu nhấn 1 sáng 80%
    expect(band2.fill).toBeUndefined();
    expect(tableCellStyle(t, 5, 1)).toMatchObject({ b: true, bt: '3px double #4472C4' });
    // tắt dải hàng → hàng 1 không còn tô
    expect(tableCellStyle({ ...t, banded: false }, 1, 1)?.fill).toBeUndefined();
    // không có kiểu → không vẽ gì
    expect(tableCellStyle({ ...t, style: '' }, 0, 0)).toBeNull();
    // ngoài bảng
    expect(tableCellStyle(t, 6, 0)).toBeNull();
  });
  it('Cột đầu/cuối, Cột dải màu, kiểu Đậm; màu chủ đề theo tệp', () => {
    const d = { r0: 0, c0: 0, r1: 4, c1: 3, style: 'TableStyleDark1', firstCol: true, lastCol: true };
    expect(tableCellStyle(d, 2, 0)).toMatchObject({ b: true });
    expect(tableCellStyle(d, 2, 3)).toMatchObject({ b: true });
    expect(tableCellStyle(d, 2, 1)?.b).toBeUndefined();
    const c = { r0: 0, c0: 0, r1: 4, c1: 3, style: 'TableStyleMedium2', banded: false, bandCols: true };
    expect(tableCellStyle(c, 2, 0)?.fill).toBeTruthy();
    expect(tableCellStyle(c, 2, 1)?.fill).toBeUndefined();
    // chủ đề của tệp: màu nhấn 1 đỏ → tiêu đề đỏ
    const theme = ['FFFFFF', '000000', 'E7E6E6', '44546A', 'C00000', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
    expect(tableCellStyle({ r0: 0, c0: 0, r1: 3, c1: 1 }, 0, 0, theme)?.fill).toBe('#C00000');
  });
  it('tên bảng: hợp lệ, trùng, giống địa chỉ ô; tên kế tiếp', () => {
    expect(tableNameError('Doanh_so', [])).toBe('');
    expect(tableNameError('Bảng 1', [])).not.toBe('');
    expect(tableNameError('A1', [])).toMatch(/tham chiếu ô/);
    expect(tableNameError('R1C1', [])).toMatch(/tham chiếu ô/);
    expect(tableNameError('bảng1', ['Bảng1'])).toMatch(/đã được dùng/);
    const s = sheet('S'); s.tables = [{ r0: 0, c0: 0, r1: 2, c1: 1, name: 'Bảng1' }];
    expect(nextTableName([s])).toBe('Bảng2');
  });
  it('tự mở rộng khi gõ ngay dưới/bên phải bảng; bộ lọc đi theo', () => {
    const s = sheet('S');
    s.tables = [{ r0: 0, c0: 0, r1: 2, c1: 1, name: 'Bảng1' }];
    s.filter = { r0: 0, c0: 0, r1: 2, c1: 1, hide: {} };
    s.cells.A1 = { v: 'Tên' }; s.cells.B1 = { v: 'Cột1' };
    s.cells.A4 = { v: 'mới' };
    expect(autoExpand(s, 3, 0)).toBe(true);
    expect(tablesOf(s)[0]).toMatchObject({ r1: 3 });
    expect(s.filter).toMatchObject({ r1: 3 });
    s.cells.C3 = { v: '5' };
    expect(autoExpand(s, 2, 2)).toBe(true);
    expect(tablesOf(s)[0]).toMatchObject({ c1: 2 });
    expect(s.cells.C1.v).toBe('Cột2'); // tên cột mới không trùng
    expect(autoExpand(s, 10, 10)).toBe(false);
    // dữ liệu cũ chỉ có tableStyle vẫn đọc được
    const old = sheet('O'); old.tableStyle = { r0: 0, c0: 0, r1: 3, c1: 1 };
    expect(tableAt(old, 2, 1)).toBeTruthy();
  });
  it('Chuyển thành vùng dữ liệu giữ dáng bảng bằng định dạng ô (không đè định dạng tự đặt)', () => {
    const s = sheet('S'); const t = { r0: 0, c0: 0, r1: 3, c1: 1 };
    s.cells.A1 = { v: 'Tên' }; s.cells.B1 = { v: 'Giá', s: { fill: '#FF0000' } };
    bakeTableStyle(s, t);
    expect(s.cells.A1.s).toMatchObject({ fill: '#4472C4', color: '#FFFFFF', b: true });
    expect(s.cells.B1.s?.fill).toBe('#FF0000');
  });
  it('XLSX: ghi/đọc nhiều bảng một trang với kiểu và tùy chọn; sổ mới có theme1.xml; openpyxl đọc đúng', async () => {
    const s = sheet('Bảng');
    ['Khoản', 'Giá trị'].forEach((h, c) => (s.cells[addr(0, c)] = { v: h }));
    for (let r = 1; r <= 4; r++) { s.cells[addr(r, 0)] = { v: `K${r}` }; s.cells[addr(r, 1)] = { v: String(r * 10) }; }
    s.cells[addr(5, 0)] = { v: 'Tổng' }; s.cells[addr(5, 1)] = { v: '=SUBTOTAL(109,B2:B5)' };
    ['Mã', 'SL', 'Ghi chú'].forEach((h, k) => (s.cells[addr(0, 4 + k)] = { v: h }));
    for (let r = 1; r <= 3; r++) for (let k = 0; k < 3; k++) s.cells[addr(r, 4 + k)] = { v: `${r}-${k}` };
    for (let r = 10; r <= 12; r++) for (let k = 0; k < 2; k++) s.cells[addr(r, k)] = { v: String(r + k) };
    s.tables = [
      { r0: 0, c0: 0, r1: 5, c1: 1, name: 'Chi_phi', style: 'TableStyleLight9', total: true, firstCol: true },
      { r0: 0, c0: 4, r1: 3, c1: 6, name: 'Danh_muc', style: 'TableStyleDark3', banded: false, bandCols: true, lastCol: true },
      { r0: 10, c0: 0, r1: 12, c1: 1, name: 'Khong_tieu_de', style: '', noHeader: true, hdr: ['Cột A', 'Cột B'] },
    ];
    s.filter = { r0: 0, c0: 0, r1: 4, c1: 1, hide: {} };
    const out = await writeXlsx([s], { active: 0 });
    const p = join(OUT, 'tables.xlsx'); writeFileSync(p, out);
    const zip = await JSZip.loadAsync(out);
    expect(zip.file('xl/theme/theme1.xml')).toBeTruthy();
    expect(Object.keys(zip.files).filter((f) => /^xl\/tables\/table\d+\.xml$/.test(f))).toHaveLength(3);
    const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import json, sys
from openpyxl import load_workbook
ws = load_workbook(sys.argv[1]).active
print(json.dumps({t.name: {'ref': t.ref, 'style': t.tableStyleInfo.name if t.tableStyleInfo else None, 'rows': t.tableStyleInfo.showRowStripes if t.tableStyleInfo else None, 'first': t.tableStyleInfo.showFirstColumn if t.tableStyleInfo else None, 'hdr': t.headerRowCount, 'tot': t.totalsRowCount, 'af': t.autoFilter.ref if t.autoFilter else None} for t in ws.tables.values()}))
`, p]).toString());
    expect(info.Chi_phi).toMatchObject({ ref: 'A1:B6', style: 'TableStyleLight9', first: true, tot: 1, af: 'A1:B5' });
    expect(info.Danh_muc).toMatchObject({ ref: 'E1:G4', style: 'TableStyleDark3', rows: false });
    expect(info.Khong_tieu_de).toMatchObject({ ref: 'A11:B13', hdr: 0 });
    const again = await readXlsx(toBuf(out));
    const ts = tablesOf(again.book[0]);
    expect(ts).toHaveLength(3);
    expect(ts[0]).toMatchObject({ r0: 0, c0: 0, r1: 5, c1: 1, name: 'Chi_phi', style: 'TableStyleLight9', total: true, firstCol: true });
    expect(ts[1]).toMatchObject({ name: 'Danh_muc', style: 'TableStyleDark3', banded: false, bandCols: true, lastCol: true });
    expect(ts[2]).toMatchObject({ name: 'Khong_tieu_de', noHeader: true, hdr: ['Cột A', 'Cột B'] });
    expect(ts[2].style ?? '').toBe('');
    expect(again.book[0].filter).toMatchObject({ r0: 0, c0: 0, r1: 4, c1: 1 });
    expect(again.book[0].theme?.[4]).toBe('4472C4');
  });
});

import { getValue, renameStructured, resolveStructured, shiftFormula, type Book } from '../../src/apps/formula';
describe('Tham chiếu có cấu trúc của bảng như Excel', () => {
  // Bảng "BangNhanSu" A1:C5 trên trang "Danh sách": tiêu đề Tên | Lương | Thưởng, 3 hàng dữ liệu, hàng tổng ở hàng 5
  const S0: Record<string, string> = {
    A1: 'Tên', B1: 'Lương', C1: 'Số giờ làm', D1: 'Ghi chú', A2: 'An', B2: '100', C2: '8', A3: 'Bình', B3: '200', C3: '6', A4: 'Chi', B4: '300', C4: '7',
    A5: 'Tổng', B5: '=SUBTOTAL(109,[Lương])', C5: '=SUBTOTAL(101,BangNhanSu[Số giờ làm])',
    D2: '=[@Lương]*2', D3: '=BangNhanSu[@Lương]+[@[Số giờ làm]]',
  };
  const S1: Record<string, string> = {
    A1: '=SUM(BangNhanSu[Lương])', A2: '=ROWS(BangNhanSu)', A3: '=COUNTA(BangNhanSu[#Headers])', A4: '=BangNhanSu[[#Totals],[Lương]]',
    A5: '=SUM(BangNhanSu[[Lương]:[Số giờ làm]])', A6: '=COUNTA(BangNhanSu[#All])', A7: '=SUM(BangNhanSu[Không có])', A8: '=INDEX(BangNhanSu[Tên],2)',
  };
  const sheets = [S0, S1];
  const book: Book = {
    names: ['Danh sách', 'Báo cáo'], raw: (s, a) => sheets[s]?.[a] ?? '',
    tables: [{ name: 'BangNhanSu', si: 0, r0: 0, c0: 0, r1: 4, c1: 3, header: true, total: true, cols: ['Tên', 'Lương', 'Số giờ làm', 'Ghi chú'] }],
  };
  const val = (s: number, a: string) => { try { return getValue(book, s, a); } catch (e) { return (e as Error).message; } };
  it('tính đúng các dạng tham chiếu', () => {
    expect(val(0, 'B5')).toBe(600);
    expect(val(0, 'C5')).toBe(7);
    expect(val(0, 'D2')).toBe(200);
    expect(val(0, 'D3')).toBe(206);
    expect(val(1, 'A1')).toBe(600);
    expect(val(1, 'A2')).toBe(3);
    expect(val(1, 'A3')).toBe(4);
    expect(val(1, 'A4')).toBe(600);
    expect(val(1, 'A5')).toBe(621);
    expect(val(1, 'A6')).toBe(18);
    expect(val(1, 'A7')).toBe('#REF!');
    expect(val(1, 'A8')).toBe('Bình');
  });
  it('đổi sang A1, chép/dời công thức không làm hỏng phần trong ngoặc', () => {
    expect(resolveStructured('SUM(BangNhanSu[Lương])', book, 1, 'A1')).toBe("SUM('Danh sách'!B2:B4)");
    expect(resolveStructured('[@Lương]*2', book, 0, 'D3')).toBe('B3*2');
    expect(shiftFormula('=SUM(Bang[Q1])+A1', 1, 0)).toBe('=SUM(Bang[Q1])+A2');
  });
  it('đổi tên cột / tên bảng sửa công thức theo', () => {
    expect(renameStructured('=SUBTOTAL(109,[Lương])', 'BangNhanSu', { col: 'Lương' }, 'Lương CB', true)).toBe('=SUBTOTAL(109,[Lương CB])');
    expect(renameStructured('=BangNhanSu[@Lương]+[@[Số giờ làm]]', 'BangNhanSu', { col: 'Số giờ làm' }, 'Giờ', true)).toBe('=BangNhanSu[@Lương]+[@[Giờ]]');
    expect(renameStructured('=SUM(BangNhanSu[[#Totals],[Lương]])', 'BangNhanSu', { col: 'Lương' }, 'Lương#1', false)).toBe("=SUM(BangNhanSu[[#Totals],[Lương'#1]])");
    expect(renameStructured('=ROWS(BangNhanSu)+SUM(bangnhansu[Lương])', 'BangNhanSu', { table: 'BangNhanSu' }, 'NhanSu', false)).toBe('=ROWS(NhanSu)+SUM(NhanSu[Lương])');
  });
});
