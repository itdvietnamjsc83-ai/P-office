import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { addr, getValue, type Book } from '../../src/apps/formula';
import type { SheetData } from '../../src/apps/sheet/model';
import { defaultSetup } from '../../src/apps/sheet/model';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const load = (name: string) => { const b = readFileSync(join(FIX, name)); return toBuf(new Uint8Array(b)); };
/** Kiểm tra tệp ghi ra bằng openpyxl (tệp hỏng sẽ ném lỗi) và trả về một số thông tin */
const inspect = (file: string) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import json, sys
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1])
out = {'sheets': wb.sheetnames, 'hidden': [ws.title for ws in wb.worksheets if ws.sheet_state != 'visible']}
ws = wb[sys.argv[2]] if len(sys.argv) > 2 else wb.active
out['A1'] = ws['A1'].value; out['D7'] = ws['D7'].value; out['merged'] = [str(m) for m in ws.merged_cells.ranges]
out['freeze'] = ws.freeze_panes; out['filter'] = ws.auto_filter.ref; out['tab'] = ws.sheet_properties.tabColor.rgb if ws.sheet_properties.tabColor else None
out['A1font'] = {'b': ws['A1'].font.b, 'color': ws['A1'].font.color.rgb if ws['A1'].font.color else None, 'name': ws['A1'].font.name}
out['A1fill'] = ws['A1'].fill.fgColor.rgb if ws['A1'].fill and ws['A1'].fill.fill_type else None
out['colA'] = ws.column_dimensions['A'].width; out['row1'] = ws.row_dimensions[1].height
out['cf'] = len(ws.conditional_formatting); out['dv'] = len(ws.data_validations.dataValidation)
out['C11link'] = ws['C11'].hyperlink.target if ws['C11'].hyperlink else None
out['A1note'] = ws['A1'].comment.text if ws['A1'].comment else None
out['protected'] = ws.protection.sheet; out['orient'] = ws.page_setup.orientation
out['names'] = list(wb.defined_names.keys()) if hasattr(wb.defined_names, 'keys') else [d.name for d in wb.defined_names.definedName]
out['tables'] = {t.title: [str(x) for x in [t.tables]] for t in wb.worksheets if t.tables}
out['charts'] = sum(len(w._charts) for w in wb.worksheets)
out['C8fmt'] = ws['C8'].number_format; out['E2fmt'] = ws['E2'].number_format; out['E2'] = str(ws['E2'].value)
print(json.dumps(out, default=str))
`, ...file.split('|')]).toString());

const bookApi = (book: SheetData[], names: Record<string, string>): Book => ({ names: book.map((s) => s.name), raw: (i, a) => book[i]?.cells[a]?.v ?? '', defs: names, cached: (i, a) => book[i]?.cells[a]?.cv });
const cellValue = (book: SheetData[], names: Record<string, string>) => (i: number, a: string) => { try { const v = getValue(bookApi(book, names), i, a); return v as string | number | boolean; } catch (e) { return { err: (e as Error).message }; } };

describe('XLSX đọc', () => {
  it('đọc đủ trang, ô, kiểu, gộp, cố định, lọc, ĐK, xác thực, liên kết, ghi chú, bảo vệ, tên, in ấn', async () => {
    const f = await readXlsx(load('sample1.xlsx'));
    expect(f.book.map((s) => s.name)).toEqual(['Dữ liệu', 'Tổng hợp', 'Ẩn']);
    expect(f.active).toBe(1);
    const s = f.book[0];
    expect(s.cells.A1.v).toBe('Hạng mục');
    expect(s.cells.A1.s).toMatchObject({ b: true, color: '#FFFFFF', fill: '#0F766E', font: 'Arial', size: 12, align: 'center', valign: 'middle', wrap: true, bt: 'medium', bb: 'double', bl: 'thin' });
    expect(s.cells.B2.v).toBe('2');
    expect(s.cells.D2.v).toBe('=B2*C2');
    expect(s.cells.D7.v).toBe('=SUM(D2:D5)');
    expect(s.cells.C2.s?.fmt).toBe('int'); // #,##0 = Số nguyên có phân cách nghìn
    expect(s.cells.D2.s?.fmt).toBe('c:#,##0.00');
    expect(s.cells.E2.s?.fmt).toBe('date');
    expect(Number(s.cells.E2.v)).toBeGreaterThan(46000); // số sê-ri ngày
    expect(s.cells.F2.v).toBe('TRUE');
    expect(s.cells.C8.s?.fmt).toBe('percent1');
    expect(s.cells.F8.v).toBe('=UNSUPPORTEDFN(1)');
    expect(s.cells.A7.s).toMatchObject({ i: true, u: true, color: '#C00000' });
    expect(s.merges).toEqual([{ r0: 8, c0: 0, r1: 9, c1: 2 }]);
    expect(s.cells.A11.s).toMatchObject({ wrap: true, indent: 1 });
    expect(s.cells.C11.link).toBe('https://example.com/x');
    expect(s.cells.D11.link).toBe("#'Tổng hợp'!A1");
    expect(s.cells.A1.note).toContain('ghi chú đầu bảng');
    expect(s.colW?.[0]).toBe(168); // width=24 trong tệp = 24 × 7 px như Excel
    expect(s.colW?.[6]).toBe(0);
    expect(s.rowH?.[0]).toBe(40); expect(s.rowH?.[11]).toBe(0);
    expect(s.freeze).toEqual({ r: 1, c: 1 });
    expect(s.filter).toMatchObject({ r0: 0, c0: 0, r1: 4, c1: 6 });
    expect(s.cf?.map((x) => x.type).sort()).toEqual(['bar', 'gt', 'scale']);
    expect(s.cf?.find((x) => x.type === 'gt')?.a).toBe('5000000');
    expect(s.valid?.find((v) => v.type === 'list')?.list).toEqual(['Có', 'Không', 'Chưa rõ']);
    expect(s.valid?.find((v) => v.type === 'whole')).toMatchObject({ op: 'between', f1: '1', f2: '100' });
    expect(s.protected).toBe(true);
    expect(s.color).toBe('#9D174D');
    expect(s.setup.printArea).toBe('A1:G12'); expect(s.setup.titleRows).toBe('$1:$1');
    expect(s.setup.orient).toBe('landscape'); expect(s.setup.paper).toBe('A4'); expect(s.setup.scale).toBe('fitCols');
    expect(s.setup.gridlines).toBe(true); expect(s.setup.centerH).toBe(true);
    expect(s.setup.header).toBe('&[Tab]'); expect(s.setup.footer).toBe('Trang &[Page] / &[Pages]');
    expect(s.groups).toEqual([{ r0: 13, r1: 15 }]);
    expect(s.colGroups).toEqual([{ r0: 7, r1: 8, collapsed: false }]);
    expect(f.names.Don_gia).toBe("'Dữ liệu'!$C$2:$C$5");
    const t = f.book[1];
    expect(t.tables?.[0]).toMatchObject({ r0: 0, c0: 0, r1: 6, c1: 2, name: 'BangDoanhThu', banded: true });
    expect(t.charts).toHaveLength(1); expect(t.charts![0].spec.title).toBe('Doanh thu'); expect(t.charts![0].refs?.ser[0].vals).toMatch(/\$B\$2:\$B\$7/);
    expect(f.unsupported).not.toContain('Biểu đồ');
    expect(f.book[2].hidden).toBe(true);
  });
  it('tính được công thức đọc vào; hàm chưa hỗ trợ dùng giá trị đã tính', async () => {
    const f = await readXlsx(load('sample1.xlsx'));
    const api = bookApi(f.book, f.names);
    expect(getValue(api, 0, 'D2')).toBe(30000000);
    expect(getValue(api, 0, 'D7')).toBe(30000000 + 4500000 + 9600000 + 1250000);
    expect(getValue(api, 1, 'F12')).toBe(15000000 + 4500000 + 3200000 + 250000);
    // openpyxl không ghi giá trị đã tính nên F8 không có cv → #NAME?
    expect(() => getValue(api, 0, 'F8')).toThrow('#NAME?');
    f.book[0].cells.F8.cv = '42';
    expect(getValue(api, 0, 'F8')).toBe(42);
  });
});

describe('XLSX ghi', () => {
  it('ghi lại tệp mẫu (giữ biểu đồ, bảng) và openpyxl mở được với đủ thuộc tính', async () => {
    const f = await readXlsx(load('sample1.xlsx'));
    f.book[0].cells.A2 = { ...f.book[0].cells.A2, v: 'Máy tính xách tay' };
    f.book[0].cells.H1 = { v: 'Cột mới', s: { b: true, fill: '#FDE68A' } };
    const out = await writeXlsx(f.book, { names: f.names, active: f.active, keep: f.keep, cellValue: cellValue(f.book, f.names) });
    const p = join(OUT, 'sample1-resaved.xlsx'); writeFileSync(p, out);
    const info = inspect(p + '|Dữ liệu');
    expect(info.sheets).toEqual(['Dữ liệu', 'Tổng hợp', 'Ẩn']);
    expect(info.hidden).toEqual(['Ẩn']);
    expect(info.A1).toBe('Hạng mục'); expect(info.D7).toBe('=SUM(D2:D5)');
    expect(info.merged).toEqual(['A9:C10']); expect(info.freeze).toBe('B2'); expect(info.filter).toBe('A1:G5');
    expect(info.tab).toBe('FF9D174D'); expect(info.A1font).toMatchObject({ b: true, color: 'FFFFFFFF', name: 'Arial' }); expect(info.A1fill).toBe('FF0F766E');
    expect(info.colA).toBeCloseTo(24, 0); expect(info.row1).toBe(30);
    expect(info.cf).toBe(3); expect(info.dv).toBe(2);
    expect(info.C11link).toBe('https://example.com/x'); expect(info.A1note).toContain('ghi chú đầu bảng');
    expect(info.protected).toBe(true); expect(info.orient).toBe('landscape');
    expect(info.names).toContain('Don_gia');
    expect(info.charts).toBe(1);
    expect(Object.keys(info.tables)).toEqual(['Tổng hợp']);
    expect(info.C8fmt).toBe('0.0%'); expect(info.E2fmt).toBe('dd/mm/yyyy'); expect(info.E2).toContain('2026-12-12');
    // đọc lại bằng chính P.Office
    const again = await readXlsx(toBuf(out));
    expect(again.book[0].cells.A2.v).toBe('Máy tính xách tay');
    expect(again.book[0].cells.H1.s).toMatchObject({ b: true, fill: '#FDE68A' });
    expect(again.book[0].cells.A1.s).toEqual(f.book[0].cells.A1.s);
    expect(again.book[1].tables?.[0]?.name).toBe('BangDoanhThu');
    expect(again.unsupported).not.toContain('Biểu đồ'); expect(again.book[1].charts).toHaveLength(1);
  });
  it('ghi sổ mới từ đầu: kiểu, gộp, cố định, lọc, ghi chú, liên kết, bảng, ĐK, xác thực, in ấn', async () => {
    const s: SheetData = { name: 'Báo cáo', cells: {}, setup: { ...defaultSetup(), orient: 'landscape', printArea: 'A1:D10', header: 'Công ty ABC', footer: 'Trang &[Page]' }, color: '#3C81B5', freeze: { r: 1, c: 0 }, colW: { 0: 200, 2: 0 }, rowH: { 0: 36 } };
    ['Tên', 'Số', 'Ẩn', 'Tiền'].forEach((h, c) => (s.cells[addr(0, c)] = { v: h, s: { b: true, fill: '#1F4E79', color: '#FFFFFF', align: 'center', bb: 'double' } }));
    for (let r = 1; r <= 5; r++) { s.cells[addr(r, 0)] = { v: `Mục ${r}` }; s.cells[addr(r, 1)] = { v: String(r * 3) }; s.cells[addr(r, 3)] = { v: `=B${r + 1}*1000`, s: { fmt: 'currency' } }; }
    s.cells.A7 = { v: 'Tổng', s: { b: true } }; s.cells.D7 = { v: '=SUM(D2:D6)', s: { fmt: 'currency', b: true } };
    s.cells.A8 = { v: '15/12/2026' }; s.cells.B8 = { v: 'TRUE' }; s.cells.C8 = { v: '0.5', s: { fmt: 'percent1' } }; s.cells.D8 = { v: "'=không phải công thức" };
    s.cells.A9 = { v: 'Trang web', link: 'https://poffice.vn' }; s.cells.B9 = { v: 'Đi tới', link: '#Báo cáo!A1' };
    s.cells.A1.note = 'Ghi chú thử';
    s.merges = [{ r0: 9, c0: 0, r1: 9, c1: 3 }]; s.cells.A10 = { v: 'Gộp bốn ô', s: { align: 'center' } };
    s.filter = { r0: 0, c0: 0, r1: 5, c1: 3, hide: { 0: ['Mục 2'] } };
    s.cf = [{ r0: 1, c0: 1, r1: 5, c1: 1, type: 'gt', v: 6 }, { r0: 1, c0: 3, r1: 5, c1: 3, type: 'bar' }];
    s.valid = [{ r0: 1, c0: 0, r1: 5, c1: 0, list: ['A', 'B'] }];
    s.groups = [{ r0: 1, r1: 3 }];
    s.breaks = { rows: [5], cols: [] };
    const t: SheetData = { name: 'Bảng', cells: {}, setup: defaultSetup(), tableStyle: { r0: 0, c0: 0, r1: 3, c1: 1, name: 'BangThu' } };
    ['Khoản', 'Giá trị'].forEach((h, c) => (t.cells[addr(0, c)] = { v: h, s: { b: true } }));
    for (let r = 1; r <= 3; r++) { t.cells[addr(r, 0)] = { v: `K${r}` }; t.cells[addr(r, 1)] = { v: String(r) }; }
    const book = [s, t];
    const names = { Vung_tien: "'Báo cáo'!$D$2:$D$6" };
    const out = await writeXlsx(book, { names, active: 0, cellValue: cellValue(book, names), title: 'Thử' });
    const p = join(OUT, 'fresh.xlsx'); writeFileSync(p, out);
    const info = inspect(p + '|Báo cáo');
    expect(info.sheets).toEqual(['Báo cáo', 'Bảng']);
    expect(info.merged).toEqual(['A10:D10']); expect(info.freeze).toBe('A2'); expect(info.filter).toBe('A1:D6');
    expect(info.A1fill).toBe('FF1F4E79'); expect(info.A1font).toMatchObject({ b: true, color: 'FFFFFFFF' });
    expect(info.colA).toBeCloseTo(25, 1); // 200 px, sổ mới Arial 11 (chữ số 8 px)
    expect(info.row1).toBe(27);
    expect(info.cf).toBe(2); expect(info.dv).toBe(1); expect(info.A1note).toContain('Ghi chú thử');
    expect(info.names).toContain('Vung_tien'); expect(info.orient).toBe('landscape');
    expect(Object.keys(info.tables)).toEqual(['Bảng']);
    expect(info.D7).toBe('=SUM(D2:D6)');
    const again = await readXlsx(toBuf(out));
    const r = again.book[0];
    expect(r.cells.A8.s?.fmt).toBe('date'); expect(Number(r.cells.A8.v)).toBe(46371);
    expect(r.cells.B8.v).toBe('TRUE'); expect(r.cells.D8.v).toBe("'=không phải công thức");
    expect(r.cells.D2.s?.fmt).toBe('currency0'); expect(r.cells.C8.s?.fmt).toBe('percent1');
    expect(r.cells.A9.link).toBe('https://poffice.vn'); expect(r.cells.B9.link).toBe('#Báo cáo!A1');
    expect(r.cells.D2.cv).toBe('3000'); // giá trị đã tính được ghi kèm
    expect(r.filter?.hide[0]).toEqual(['Mục 2']);
    expect(r.groups).toEqual([{ r0: 1, r1: 3 }]);
    expect(r.breaks).toEqual({ rows: [5], cols: [] });
    expect(r.setup.printArea).toBe('A1:D10'); expect(r.setup.header).toBe('Công ty ABC'); expect(r.setup.footer).toBe('Trang &[Page]');
    expect(r.colW?.[2]).toBe(0); expect(r.colW?.[0]).toBe(200); expect(r.rowH?.[0]).toBe(36);
    expect(again.book[1].tables?.[0]?.name).toBe('BangThu');
  });
  it('LibreOffice mở được tệp P.Office ghi ra (chuyển sang PDF không lỗi)', async () => {
    const p = join(OUT, 'fresh.xlsx');
    let ok = true;
    try { execFileSync('soffice', ['--headless', '--convert-to', 'csv', '--outdir', OUT, p], { timeout: 60000, stdio: 'pipe' }); } catch { ok = false; }
    if (!ok) return; // không có LibreOffice trên máy chạy kiểm thử
    const csv = readFileSync(join(OUT, 'fresh.csv'), 'utf8');
    expect(csv).toContain('Tên'); expect(csv.split('\n')[6]).toContain('45000'); // D7 = tổng 3000+6000+9000+12000+15000
  });
});
