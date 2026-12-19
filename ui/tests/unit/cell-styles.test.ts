import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import JSZip from 'jszip';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { applyNamedStyle, builtinStyles, customStyles, findStyle, styleFromCell, styleNameError } from '../../src/apps/sheet/cell-styles';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const sheet = (cells: SheetData['cells'], extra: Partial<SheetData> = {}): SheetData => ({ name: 'Kiểu', setup: defaultSetup(), cells, ...extra });

describe('Kiểu ô (S21)', () => {
  it('áp kiểu: chỉ thay các nhóm định dạng kiểu bao gồm (như Excel)', () => {
    const good = builtinStyles().find((x) => x.name === 'Good')!;
    const s = applyNamedStyle({ b: true, fill: '#FF0000', fmt: 'number2', align: 'center' }, good);
    // Phông + Tô màu bị thay; Số, Căn chỉnh giữ nguyên
    expect(s).toEqual({ color: '#006100', fill: '#C6EFCE', fmt: 'number2', align: 'center', cs: 'Good' });
    const comma = builtinStyles().find((x) => x.name === 'Comma')!;
    expect(applyNamedStyle({ b: true, cs: 'Good' }, comma)).toEqual({ b: true, fmt: 'number2', cs: 'Comma' });
    const normal = builtinStyles().find((x) => x.name === 'Normal')!;
    expect(applyNamedStyle({ b: true, fill: '#FF0000', bt: 'thin', cs: 'Good' }, normal)).toEqual({});
    const h1 = builtinStyles().find((x) => x.name === 'Heading 1')!;
    expect(h1).toMatchObject({ builtin: 16, inc: ['font', 'border'], s: { b: true, size: 15, bb: 'thick' } });
    // 20% - Accent1 → builtinId 30; Accent6 → 49; 60% - Accent6 → 52
    const ids = Object.fromEntries(builtinStyles().map((x) => [x.name, x.builtin]));
    expect([ids['20% - Accent1'], ids['40% - Accent1'], ids['60% - Accent1'], ids.Accent1, ids['60% - Accent6'], ids.Accent6]).toEqual([30, 31, 32, 29, 52, 49]);
  });

  it('kiểu mới theo ví dụ, kiểm tra tên trùng', () => {
    const ns = styleFromCell('Tiêu đề bảng', { b: true, fill: '#DDEBF7', fmt: 'number0', bb: 'thin' }, ['font', 'fill']);
    expect(ns).toEqual({ name: 'Tiêu đề bảng', inc: ['font', 'fill'], s: { b: true, fill: '#DDEBF7' } });
    const book = [sheet({}, { cellStyles: [ns] })];
    expect(styleNameError('tiêu đề BẢNG', book)).toBe('Đã có kiểu tên này.');
    expect(styleNameError('Tốt', book)).toBe('Đã có kiểu tên này.');
    expect(styleNameError('Good', book)).toBe('Đã có kiểu tên này.');
    expect(styleNameError('  ', book)).toBe('Hãy nhập tên kiểu.');
    expect(styleNameError('Kiểu riêng', book)).toBeNull();
    expect(findStyle(book, 'TIÊU ĐỀ BẢNG')?.name).toBe('Tiêu đề bảng');
  });

  it('XLSX: ghi kiểu dựng sẵn + kiểu tùy chỉnh + màu viền; openpyxl và P.Office đọc lại; mở lại rồi xóa kiểu', async () => {
    const custom = { name: 'Nổi bật', inc: ['font', 'fill', 'border'] as const, s: { b: true, color: '#C00000', fill: '#FFF2CC', bb: 'double' as const, bbC: '#C00000' } };
    const all = builtinStyles();
    const cells: SheetData['cells'] = {
      A1: { v: 'Tốt', s: applyNamedStyle(undefined, all.find((x) => x.name === 'Good')!) },
      A2: { v: 'Đề mục', s: applyNamedStyle(undefined, all.find((x) => x.name === 'Heading 1')!) },
      A3: { v: '1234,5', s: applyNamedStyle(undefined, all.find((x) => x.name === 'Comma')!) },
      A4: { v: 'Riêng', s: applyNamedStyle(undefined, { ...custom, inc: [...custom.inc] }) },
      A5: { v: 'Nhập', s: applyNamedStyle(undefined, all.find((x) => x.name === 'Input')!) },
    };
    const out = await writeXlsx([sheet(cells, { cellStyles: [{ ...custom, inc: [...custom.inc] }] })], { active: 0 });
    const p = join(OUT, 'cell-styles.xlsx'); writeFileSync(p, out);
    const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import json, sys
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1]); ws = wb.active
print(json.dumps({'styles': [ws[a].style for a in ('A1','A2','A3','A4','A5')], 'named': list(wb.style_names),
  'a2b': ws['A2'].border.bottom.style, 'a2c': ws['A2'].border.bottom.color.rgb, 'a5c': ws['A5'].border.left.color.rgb, 'a4fill': ws['A4'].fill.fgColor.rgb}))
`, p]).toString());
    expect(info.styles).toEqual(['Good', 'Heading 1', 'Comma', 'Nổi bật', 'Input']);
    expect(info.named).toEqual(expect.arrayContaining(['Normal', 'Good', 'Heading 1', 'Comma', 'Nổi bật', 'Input']));
    expect(info.a2b).toBe('thick'); // Heading 1 của Excel: viền dưới thick (Heading 3: medium)
    expect(info.a2c).toBe('FF4472C4');
    expect(info.a5c).toBe('FF7F7F7F');
    expect(info.a4fill).toBe('FFFFF2CC');
    // P.Office đọc lại: tên kiểu của ô, kiểu tùy chỉnh, màu viền
    const f = await readXlsx(toBuf(out));
    const b = f.book[0];
    expect(['A1', 'A2', 'A3', 'A4', 'A5'].map((a) => b.cells[a].s?.cs)).toEqual(['Good', 'Heading 1', 'Comma', 'Nổi bật', 'Input']);
    expect(b.cells.A2.s).toMatchObject({ bb: 'thick', bbC: '#4472C4', b: true, size: 15 });
    expect(customStyles(f.book)).toEqual([{ name: 'Nổi bật', inc: ['font', 'border', 'fill'], s: expect.objectContaining({ b: true, color: '#C00000', fill: '#FFF2CC', bb: 'double', bbC: '#C00000' }) }]);
    // mở lại (giữ styles.xml gốc), xóa kiểu tùy chỉnh và thêm kiểu mới khi lưu
    const book2 = f.book.map((s) => ({ ...s, cellStyles: [{ name: 'Mới', inc: ['fill' as const], s: { fill: '#E2EFDA' } }] }));
    book2[0].cells = { ...book2[0].cells, A4: { v: 'Riêng', s: { b: true } }, B1: { v: 'x', s: { fill: '#E2EFDA', cs: 'Mới' } } };
    const out2 = await writeXlsx(book2, { active: 0, keep: toBuf(out) });
    const xml = await (await JSZip.loadAsync(out2)).file('xl/styles.xml')!.async('string');
    expect(xml).not.toContain('name="Nổi bật"');
    expect(xml).toContain('name="Mới"');
    expect((/<cellStyles count="(\d+)"/.exec(xml) ?? [])[1]).toBe(String((xml.match(/<cellStyle /g) ?? []).length));
    const again = await readXlsx(toBuf(out2));
    expect(again.book[0].cells.B1.s?.cs).toBe('Mới');
    expect(again.book[0].cells.A1.s?.cs).toBe('Good');
    expect(customStyles(again.book).map((x) => x.name)).toEqual(['Mới']);
    const p2 = join(OUT, 'cell-styles-2.xlsx'); writeFileSync(p2, out2);
    const st2 = execFileSync('python3', ['-I', '-c', `
import sys
from openpyxl import load_workbook
ws = load_workbook(sys.argv[1]).active
print(ws['B1'].style, ws['A1'].style)
`, p2]).toString().trim();
    expect(st2).toBe('Mới Good');
  });
});
