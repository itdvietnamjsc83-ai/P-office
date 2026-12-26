/** Vùng ô ở bộ nhớ tạm hệ thống: Excel, Sheet, Writer, Word → lưới ô (shell/clip-table) và ô của Sheet (sheet/clip) – 23/12/2026 */
import { describe, it, expect } from 'vitest';
import { parseClipGrid } from '../../src/shell/clip-table';
import { clipText, parseTsv, readClip } from '../../src/apps/sheet/clip';

const D = { name: 'Arial', size: 10 };
const td = (st: string, t: string, at = '') => `<td ${at} style="${st}">${t}</td>`;

describe('Bộ nhớ tạm dạng bảng', () => {
  it('bảng chép từ Writer: viền viết tách, căn lề ở đoạn, bỏ hàng khoảng chia trang, chữ dài xuống dòng', () => {
    const B = 'border-width: 0.5pt; border-style: solid; border-color: rgb(17, 17, 17); vertical-align: middle';
    const h = `<table><tbody><tr>${td(B, '<p style="text-align: center"><b>1</b></p>')}${td(B, '<p style="text-align:left">Máy chủ</p>')}</tr>`
      + `<tr class="pg-gap pg-gap-tr"><td colspan="2" style="height:192px"></td></tr><tr>${td('border-width: medium; border-style: none; border-color: currentcolor', '<p style="text-align:right">810.000.000</p>')}${td('border-width: 0.5pt 1.5pt; border-style: solid none; border-color: rgb(255, 0, 0)', '')}</tr></tbody></table>`;
    const x = readClip(h, '', D)!;
    expect(x.cells.length).toBe(2);
    expect(x.cells[0][0]).toMatchObject({ v: '1', s: { b: true, align: 'center', valign: 'middle', wrap: true, bt: 'thin', bb: 'thin', bl: 'thin', br: 'thin' } });
    expect(x.cells[0][1]!.s!.align).toBeUndefined();
    expect(x.cells[1][0]).toMatchObject({ v: '810000000' });
    expect(x.cells[1][0]!.s!.bt).toBeUndefined();
    expect(x.cells[1][1]!.s).toMatchObject({ bt: 'thin', btC: '#FF0000', bb: 'thin' });
    expect(x.cells[1][1]!.s!.bl).toBeUndefined();
  });
  it('vùng ô chép từ Excel: kiểu ở thẻ style, ô gộp, số kiểu chữ, công thức dạng chữ không chạy; không tự bật xuống dòng', () => {
    const h = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style><!-- td {font-size:11pt;font-family:Calibri} .xl1 {border:.5pt solid windowtext;font-weight:700;text-align:center;background:#4472C4} .xl2 {mso-number-format:"\\@"} --></style></head><body><table><tr>`
      + `<td class=xl1 colspan=2>Tên</td><td class=xl2>007</td></tr><tr><td>=1+1</td><td>12,5%</td><td>1.234.567</td></tr></table></body></html>`;
    const x = readClip(h, '', D)!;
    expect(x.merges).toEqual([{ r0: 0, c0: 0, r1: 0, c1: 1 }]);
    expect(x.cells[0][0]!.s).toMatchObject({ b: true, align: 'center', fill: '#4472C4', bt: 'thin', br: 'thin' });
    expect(x.cells[0][0]!.s!.wrap).toBeUndefined();
    expect(x.cells[0][2]).toMatchObject({ v: '007', s: { fmt: 'text' } });
    expect(x.cells[1][0]!.v).toBe("'=1+1");
    expect(Number(x.cells[1][1]!.v)).toBeCloseTo(0.125);
    expect(x.cells[1][2]!.v).toBe('1234567');
  });
  it('viền 0 / none không thành viền; viền mảnh .5pt và 0.5pt như nhau', () => {
    const g = parseClipGrid(`<table><tr>${td('border:0', 'a')}${td('border:none', 'b')}${td('border:.5pt solid black', 'c')}${td('border:0.5pt solid black', 'd')}${td('border-top:2.0pt double #00f', 'e')}</tr></table>`)!;
    expect(g.cells.map((c) => c.bd.t?.w ?? 0)).toEqual([0, 0, 0.5, 0.5, 2]);
    expect(g.cells[4].bd.t).toMatchObject({ s: 'double', c: '#0000FF' });
  });
  it('chữ cách nhau bằng Tab: ô nhiều dòng, dấu nháy kép đi và về như nhau', () => {
    const rows = [['a', 'dòng 1\ndòng 2', 'có "nháy"'], ['', '5', '']];
    expect(parseTsv(clipText(rows))).toEqual(rows);
    expect(readClip('', 'x\t1.000\ny\t2,5', D)!.cells.map((r) => r.map((c) => c!.v))).toEqual([['x', '1000'], ['y', '2.5']]);
  });
});
