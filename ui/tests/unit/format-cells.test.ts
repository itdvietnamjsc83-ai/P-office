/* Hộp thoại Định dạng ô (S23): bộ định dạng số theo mã Excel, nhận dạng nhóm của thẻ Số,
   đọc/ghi XLSX đủ thuộc tính của 6 thẻ (13 kiểu viền, đường chéo, mẫu tô, gạch chân kép/kế toán, gạch ngang,
   chỉ số trên/dưới, căn Lặp đầy/Phân bố, xoay chữ, hướng đọc) – openpyxl đọc được, P.Office đọc lại giống hệt. */
import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { formatNumber, formatTextCode, xlsxNumCode } from '../../src/apps/numfmt';
import { accountingCode, codeOf, currencyCode, detectNum, numberCode } from '../../src/apps/sheet/numcats';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { defaultSetup, type SheetData, type Style } from '../../src/apps/sheet/model';
import { cellBgImage, patternImage, textDeco } from '../../src/apps/sheet/style-css';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const F = (v: number, c: string) => formatNumber(v, c).text.replace(/ /g, '_');

describe('Định dạng số theo mã Excel', () => {
  it('số, nghìn, chia triệu, phần trăm, chữ số rải, số âm, màu, điều kiện', () => {
    expect(F(1234.567, '#,##0.00')).toBe('1.234,57');
    expect(F(-1234.5, '#,##0.00;[Red](#,##0.00)')).toBe('(1.234,50)');
    expect(formatNumber(-1234.5, '#,##0.00;[Red](#,##0.00)').color).toBe('#FF0000');
    expect(formatNumber(-5, '0;[Đỏ]-0').color).toBe('#FF0000');
    expect(formatNumber(5, '[Color10]0').color).toBe('#008000');
    expect(F(0, '#,##0;-#,##0;"-"')).toBe('-');
    expect(F(1234567890, '#,##0,," tr"')).toBe('1.235 tr');
    expect(F(1234567, '0.0,,"M"')).toBe('1,2M');
    expect(F(0.125, '0.0%')).toBe('12,5%');
    expect(F(912345678, '0### ### ###')).toBe('0912 345 678');
    expect(F(123456789, '000-00-0000')).toBe('123-45-6789');
    expect(F(7, '00000')).toBe('00007');
    expect(F(12, '0.##')).toBe('12,');
    expect(F(12.5, '0.??')).toBe('12,5_');
    expect(F(-0.4, '0')).toBe('-0');
    expect(F(1234.5, '[$$-409]#,##0.00')).toBe('$1.234,50');
    expect(F(5, '[>=10]"lớn";"nhỏ"')).toBe('nhỏ');
    expect(F(50, '[>=10]"lớn";"nhỏ"')).toBe('lớn');
  });
  it('khoa học, phân số, Chung, ngày giờ', () => {
    expect(F(12345, '0.00E+00')).toBe('1,23E+04');
    expect(F(0.00012, '0.00E+00')).toBe('1,20E-04');
    expect(F(12345, '##0.0E+0')).toBe('12,3E+3');
    expect(F(1.75, '# ?/?')).toBe('1 3/4');
    expect(F(2.5, '# ?/4')).toBe('2 2/4');
    expect(F(0.5, '?/?')).toBe('1/2');
    expect(F(3.14159, '# ???/???')).toBe('3 _16/113'); // tử số đệm khoảng trắng rộng bằng chữ số
    expect(F(123456789012, 'General')).toBe('1,23457E+11');
    expect(F(0.1 + 0.2, 'General')).toBe('0,3');
    expect(F(1234567, 'General')).toBe('1234567'); // Chung không phân cách nghìn như Excel
    expect(F(1.5, '[h]:mm:ss')).toBe('36:00:00');
    expect(F(0.0006, 'mm:ss.0')).toBe('00:51,8');
    expect(F(40982.56313657407, 'dddd, dd mmmm, yyyy')).toBe('Thứ tư, 14 Tháng 3, 2012');
    expect(F(40982.56313657407, 'h:mm:ss AM/PM')).toBe('1:30:55 PM');
    expect(F(-1, 'dd/mm/yyyy')).toBe('########');
  });
  it('kế toán: ký tự lấp đầy (*) và phần chữ; mã ghi XLSX đổi màu tiếng Việt', () => {
    const acc = accountingCode(0, 1);
    expect(acc).toBe('_-* #,##0 "₫"_-;-* #,##0 "₫"_-;_-* "-" "₫"_-;_-@_-');
    const o = formatNumber(1234, acc);
    expect(o.text).toBe(' 1.234 ₫ ');
    expect(o.star).toBe(1);
    expect(formatNumber(-1234, acc)).toMatchObject({ text: '-1.234 ₫ ', star: 1 }); // dấu trừ sát lề trái, số sát lề phải
    expect(formatNumber(0, acc).text).toBe(' - ₫ ');
    expect(formatTextCode('abc', acc).text).toBe(' abc ');
    expect(formatTextCode('abc', '"Mã: "@').text).toBe('Mã: abc');
    expect(formatTextCode('abc', '0.00').text).toBe('abc');
    expect(xlsxNumCode('#,##0;[Đỏ]-#,##0;[Xanh lam]0')).toBe('#,##0;[Red]-#,##0;[Blue]0');
  });
});

describe('Thẻ Số: nhóm như Excel', () => {
  it('sinh mã và nhận dạng ngược', () => {
    expect(numberCode(2, true, 3)).toBe('#,##0.00_);[Red](#,##0.00)');
    expect(currencyCode(0, 1, 0)).toBe('#,##0 "₫"');
    expect(currencyCode(2, 2, 2)).toBe('"$"#,##0.00_);("$"#,##0.00)');
    expect(detectNum('#,##0.00_);[Red](#,##0.00)')).toMatchObject({ cat: 'number', dec: 2, sep: true, neg: 3 });
    expect(detectNum('#,##0 "₫"')).toMatchObject({ cat: 'currency', dec: 0, sym: 1, neg: 0 });
    expect(detectNum(accountingCode(2, 2))).toMatchObject({ cat: 'accounting', dec: 2, sym: 2 });
    expect(detectNum('0.0%')).toMatchObject({ cat: 'percent', dec: 1 });
    expect(detectNum('0.000E+00')).toMatchObject({ cat: 'scientific', dec: 3 });
    expect(detectNum('dd/mm/yyyy')).toMatchObject({ cat: 'date', type: 'dd/mm/yyyy' });
    expect(detectNum('[h]:mm:ss')).toMatchObject({ cat: 'time' });
    expect(detectNum('# ??/16')).toMatchObject({ cat: 'fraction' });
    expect(detectNum('0### ### ###')).toMatchObject({ cat: 'special' });
    expect(detectNum('@')).toMatchObject({ cat: 'text' });
    expect(detectNum('General')).toMatchObject({ cat: 'general' });
    expect(detectNum('0.0" kg"')).toMatchObject({ cat: 'custom', code: '0.0" kg"' });
    for (const code of ['#,##0.00', '"$"#,##0.00;[Red]"$"#,##0.00', '0%', '# ?/8', 'mmm-yy']) expect(codeOf(detectNum(code))).toBe(code);
  });
});

describe('Kiểu hiển thị (CSS) của ô', () => {
  it('gạch chân kép, gạch ngang, mẫu tô và đường chéo', () => {
    expect(textDeco({ u: true, ul: 'double', strike: true })).toEqual({ textDecorationLine: 'underline line-through', textDecorationStyle: 'double' });
    expect(patternImage('lightGrid', '#FF0000')).toContain('%23FF0000');
    const img = cellBgImage({ dgU: 'thin', dgD: 'medium', dgC: '#0000FF', pat: 'gray125' })!;
    expect(img.split('linear-gradient').length - 1).toBe(2);
    expect(img).toContain('to top right'); // chéo xuống
    expect(img).toContain('url("data:image/svg+xml');
  });
});

describe('XLSX: đủ thuộc tính của hộp thoại Định dạng ô', () => {
  it('ghi – openpyxl đọc – P.Office đọc lại', async () => {
    const st: Record<string, Style> = {
      A1: { bt: 'hair', bb: 'mediumDashDotDot', bl: 'slantDashDot', br: 'thick', btC: '#FF0000', dgU: 'dashed', dgD: 'dashed', dgC: '#00B050' },
      A2: { u: true, ul: 'double', strike: true, va: 'sup' },
      A3: { u: true, ul: 'dacc', va: 'sub' },
      A4: { fill: '#FFFF00', pat: 'darkTrellis', patC: '#0070C0' },
      A5: { pat: 'gray0625' },
      A6: { align: 'dist', indent: 2, valign: 'dist', rot: -45, dir: 'rtl' },
      A7: { align: 'fill', valign: 'justify', rot: 255 },
      A8: { align: 'justify', rot: 30, fmt: 'c:#,##0;[Đỏ]-#,##0' },
    };
    const cells: SheetData['cells'] = {};
    Object.entries(st).forEach(([a, s], i) => (cells[a] = { v: String(i + 1), s }));
    const book: SheetData[] = [{ name: 'Định dạng', setup: defaultSetup(), cells }];
    const out = await writeXlsx(book, { active: 0 });
    const p = join(OUT, 'format-cells.xlsx'); writeFileSync(p, out);
    const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import json, sys
from openpyxl import load_workbook
ws = load_workbook(sys.argv[1]).active
c = lambda a: ws[a]
b = c('A1').border
print(json.dumps({
  'a1': [b.top.style, b.bottom.style, b.left.style, b.right.style, b.diagonal.style, b.diagonalUp, b.diagonalDown, b.top.color.rgb, b.diagonal.color.rgb],
  'a2': [c('A2').font.u, c('A2').font.strike, c('A2').font.vertAlign], 'a3': [c('A3').font.u, c('A3').font.vertAlign],
  'a4': [c('A4').fill.patternType, c('A4').fill.fgColor.rgb, c('A4').fill.bgColor.rgb], 'a5': c('A5').fill.patternType,
  'a6': [c('A6').alignment.horizontal, c('A6').alignment.vertical, c('A6').alignment.indent, c('A6').alignment.textRotation, c('A6').alignment.readingOrder],
  'a7': [c('A7').alignment.horizontal, c('A7').alignment.vertical, c('A7').alignment.textRotation],
  'a8': [c('A8').alignment.horizontal, c('A8').alignment.textRotation, c('A8').number_format],
}))
`, p]).toString());
    expect(info.a1).toEqual(['hair', 'mediumDashDotDot', 'slantDashDot', 'thick', 'dashed', true, true, 'FFFF0000', 'FF00B050']);
    expect(info.a2).toEqual(['double', true, 'superscript']);
    expect(info.a3).toEqual(['doubleAccounting', 'subscript']);
    expect(info.a4).toEqual(['darkTrellis', 'FF0070C0', 'FFFFFF00']);
    expect(info.a5).toBe('gray0625');
    expect(info.a6).toEqual(['distributed', 'distributed', 2, 135, 2]);
    expect(info.a7).toEqual(['fill', 'justify', 255]);
    expect(info.a8).toEqual(['justify', 30, '#,##0;[Red]-#,##0']);
    const back = (await readXlsx(toBuf(out))).book[0];
    for (const [a, s] of Object.entries(st)) {
      const exp = { ...s };
      if (a === 'A8') exp.fmt = 'c:#,##0;[Red]-#,##0'; // mã ghi tệp dùng tên màu Excel
      expect(back.cells[a].s, a).toEqual(exp);
    }
  });
});
