/* Kiểm thử Đợt 4a: ảnh, đối tượng giữ nguyên, chia cửa sổ, nhóm cột, hộp kiểm, nét vẽ (tests/fixtures/sample2.xlsx – openpyxl) */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readXlsx } from '../../src/apps/sheet/xlsx';
import { writeXlsx } from '../../src/apps/sheet/xlsx';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
if (!existsSync(join(FIX, 'sample2.xlsx'))) execFileSync('python3', ['-I', join(FIX, 'make_xlsx2.py')]);
const DOT = 'data:image/png;base64,' + readFileSync(join(FIX, 'dot.png')).toString('base64');

const inspect = (p: string) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1])
ws = wb['Báo cáo']
z = zipfile.ZipFile(sys.argv[1])
print(json.dumps({
  'images': len(ws._images), 'charts': len(ws._charts),
  'pane': [ws.sheet_view.pane.state, ws.sheet_view.pane.xSplit, ws.sheet_view.pane.ySplit, ws.sheet_view.pane.topLeftCell] if ws.sheet_view.pane else None,
  # cột liền nhau cùng thuộc tính được ghi thành một <col min max> như Excel: tra theo đoạn chứa cột
  'outline': [max([d.outline_level for d in ws.column_dimensions.values() if d.min <= i <= d.max] or [0]) for i in (1, 2, 3)],
  'f2': ws['F2'].value, 'f3': ws['F3'].value, 'g2': ws['G2'].value, 'g2type': ws['G2'].data_type,
  'names': sorted(n for n in z.namelist() if 'media' in n or 'drawing' in n or 'poffice' in n),
  'meta': json.loads(z.read('xl/poffice.json')) if 'xl/poffice.json' in z.namelist() else None,
}, default=str))`, p]).toString());

describe('XLSX đối tượng (Đợt 4a)', () => {
  it('đọc ảnh, biểu đồ Excel (giữ nguyên), chia cửa sổ, nhóm cột, ô TRUE/FALSE', async () => {
    const f = await readXlsx(readFileSync(join(FIX, 'sample2.xlsx')).buffer.slice(0) as ArrayBuffer);
    const s = f.book[0];
    expect(s.name).toBe('Báo cáo');
    const pics = s.pics ?? [];
    expect(pics).toHaveLength(1);
    const img = pics.find((p) => p.src)!; expect(img.src).toMatch(/^data:image\/png;base64,/); expect(img.w).toBeGreaterThan(100); expect(img.x).toBeGreaterThan(300); // từ cột H
    // Đợt 4d: biểu đồ Excel đọc thành biểu đồ P.Office sửa được (giữ XML gốc để ghi lại nguyên vẹn khi chưa sửa)
    const chart = s.charts![0]; expect(chart.spec.type).toBe('col'); expect(chart.raw).toContain('graphicFrame'); expect(chart.spec.series[0].values.length).toBeGreaterThan(1);
    expect(f.unsupported).not.toContain('Biểu đồ');
    expect(s.split).toMatchObject({ r: 2, c: 2 });
    expect(s.colGroups).toEqual([{ r0: 1, r1: 2, collapsed: false }]);
    expect(s.cells.F2.v).toBe('TRUE'); expect(s.cells.F3.v).toBe('FALSE');
  });
  it('ghi lại: giữ biểu đồ và ảnh gốc, thêm ảnh mới, hộp kiểm, nét vẽ, chia cửa sổ; openpyxl + LibreOffice mở được; P.Office đọc lại đủ', async () => {
    const f = await readXlsx(readFileSync(join(FIX, 'sample2.xlsx')).buffer.slice(0) as ArrayBuffer);
    const s = f.book[0];
    const chart = s.charts![0]; chart.x += 100; chart.y += 50; // di chuyển biểu đồ Excel (không sửa số liệu → giữ phần gốc)
    s.pics!.push({ id: 'new1', x: 500, y: 300, w: 60, h: 60, src: DOT, name: 'cham.png' });
    s.cells.G2 = { v: 'TRUE', s: { fmt: 'checkbox', align: 'center' } };
    s.cells.G3 = { v: 'FALSE', s: { fmt: 'checkbox', align: 'center' } };
    s.ink = [{ tool: 'pen', color: '#C00000', width: 3, pts: [[100, 100], [140, 120], [180, 100]] }];
    s.split = { r: 3, c: 1 };
    const bytes = await writeXlsx(f.book, { names: f.names, active: 0, keep: readFileSync(join(FIX, 'sample2.xlsx')).buffer.slice(0) as ArrayBuffer });
    const out = join(OUT, 'sample2-resaved.xlsx'); writeFileSync(out, bytes);
    const j = inspect(out);
    expect(j.images).toBe(2); expect(j.charts).toBe(1);
    expect(j.pane[0]).toBe('split'); expect(j.pane[3]).toBe('B4');
    expect(j.outline).toEqual([0, 1, 1]);
    expect(j.g2).toBe(true); expect(j.g2type).toBe('b');
    expect(j.meta.sheets['Báo cáo'].checks).toEqual(['G2', 'G3']); expect(j.meta.sheets['Báo cáo'].ink).toHaveLength(1);
    expect(j.names.some((n: string) => /xl\/media\/image2\.png$/.test(n))).toBe(true);
    // LibreOffice
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, out], { timeout: 120000 });
    expect(execFileSync('pdftotext', [join(OUT, 'sample2-resaved.pdf'), '-']).toString()).toContain('Writer');
    // đọc lại
    const again = await readXlsx(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
    const t = again.book[0];
    expect(t.pics).toHaveLength(2);
    expect(t.pics!.find((p) => p.name === 'cham.png')?.src).toBe(DOT);
    expect(Math.abs(t.charts![0].x - chart.x)).toBeLessThan(2); expect(t.charts![0].raw).toBeTruthy();
    expect(t.ink).toHaveLength(1); expect(t.cells.G2.s?.fmt).toBe('checkbox'); expect(t.cells.G3.v).toBe('FALSE');
    expect(t.split).toMatchObject({ r: 3, c: 1 });
  });
});
