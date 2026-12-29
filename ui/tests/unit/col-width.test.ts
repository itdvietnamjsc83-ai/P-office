import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { baseColPx, fw2px, guessMdw, mdwOf, px2fw, type SheetData } from '../../src/apps/sheet/model';
import { layoutPages, printK } from '../../src/apps/sheet/print';

const make = async (font: [string, number], fmtPr: string, cols: string, app = 'Microsoft Excel</Application><AppVersion>16.0300') => {
  const z = new JSZip(), M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006/relationships';
  z.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>');
  z.file('_rels/.rels', `<Relationships xmlns="${P}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  z.file('docProps/app.xml', `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${app}</AppVersion></Properties>`);
  z.file('xl/workbook.xml', `<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  z.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${P}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
  z.file('xl/styles.xml', `<styleSheet xmlns="${M}"><fonts count="1"><font><sz val="${font[1]}"/><name val="${font[0]}"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf fontId="0" fillId="0" borderId="0"/><xf fontId="0" fillId="2" borderId="0" applyFill="1"/></cellXfs></styleSheet>`);
  z.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${M}"><sheetFormatPr ${fmtPr}/>${cols ? `<cols>${cols}</cols>` : ''}<sheetData><row r="1"><c r="A1" s="1" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>`);
  return z.generateAsync({ type: 'arraybuffer' });
};
const col = (n: number, w: number) => `<col min="${n}" max="${n}" width="${w}" customWidth="1"/>`;

describe('Độ rộng cột của tệp Excel', () => {
  it('width trong tệp đã gồm 5 px lề: đổi sang điểm ảnh và ngược lại không lệch', () => {
    expect(fw2px(9.140625, 7)).toBe(64); expect(px2fw(64, 7)).toBe(9.140625); expect(fw2px(38.140625, 7)).toBe(267);
    for (const m of [6, 7, 8, 9, 10]) for (let p = 1; p < 700; p++) expect(fw2px(px2fw(p, m), m)).toBe(p);
    expect([baseColPx(7), baseColPx(8)]).toEqual([64, 72]);
    expect(mdwOf({ defFont: { name: 'Calibri', size: 11 } })).toBe(7); expect(mdwOf({ defFont: { name: 'Arial', size: 10 } })).toBe(7); expect(mdwOf({ defFont: { name: 'Times New Roman', size: 12 } })).toBe(8);
    expect(guessMdw(9, [px2fw(100, 8), px2fw(77, 8), px2fw(33, 8)])).toBe(8); expect(guessMdw(7, [10, 20, 13.5])).toBe(7);
  });
  it('mở, lưu, mở lại: số ghi trong tệp giữ nguyên; tệp không ghi độ rộng mặc định thì 64 px như Excel; ô nền trắng vẫn nền trắng', async () => {
    const f = await readXlsx(await make(['Calibri', 11], 'defaultRowHeight="15"', col(1, 38.140625) + col(3, 7.7109375))), s = f.book[0];
    expect([s.colW?.[0], s.defColW, s.colW?.[2]]).toEqual([267, 64, 54]);
    const out = await writeXlsx(f.book, { names: f.names, active: 0, keep: f.keep }), x = await (await JSZip.loadAsync(out as never)).file('xl/worksheets/sheet1.xml')!.async('string');
    expect(x).toContain('width="38.140625"'); expect(x).toContain('width="7.7109375"'); expect(x).toContain('defaultColWidth="9.140625"');
    const g = (await readXlsx(await (await JSZip.loadAsync(out as never)).generateAsync({ type: 'arraybuffer' }))).book[0];
    expect(g.colW).toEqual(s.colW); expect(g.cells.A1.s?.fill?.toUpperCase()).toBe('#FFFFFF');
  });
  it('tệp P.Office tạo trước 1.0.35 (width chưa gồm lề) mở ra cột vẫn như cũ, lưu lại rồi mở vẫn như cũ', async () => {
    const f = await readXlsx(await make(['Arial', 11], 'defaultColWidth="13" defaultRowHeight="18"', col(1, 27.86), 'P.Office Sheet</Application><AppVersion>1.0000')), s = f.book[0];
    expect([s.colW?.[0], s.defColW]).toEqual([200, 96]);
    const out = await writeXlsx(f.book, { names: f.names, active: 0, keep: f.keep }), g = (await readXlsx(await (await JSZip.loadAsync(out as never)).generateAsync({ type: 'arraybuffer' }))).book[0];
    expect([g.colW?.[0], g.defColW]).toEqual([200, 96]);
  });
  it('tỉ lệ vừa chiều rộng là số nguyên, tính theo bề rộng chữ số trên giấy (số Excel ghi trong tệp thật: 85 %, 70 %)', () => {
    const sd = (widths: number[], orient: 'portrait' | 'landscape'): SheetData => ({ name: 'A', cells: { [`${String.fromCharCode(64 + widths.length)}1`]: { v: 'x' } }, defFont: { name: 'Arial', size: 10 }, colW: Object.fromEntries(widths.map((w, i) => [i, w])),
      setup: { paper: 'A4', orient, margins: [1.9, 1.27, 1.9, 1.27], scale: 'fitCols', titleRows: '', printArea: '', header: '', footer: '' } as never });
    expect(printK(sd([64], 'portrait'))).toBeCloseTo(1.059, 2);
    const L = layoutPages(sd([50, 267, 64, 111, 121, 135, 105, 141, 178], 'landscape'));
    expect(L.scale * 100).toBeCloseTo(Math.round(L.scale * 100), 6); expect(L.scale).toBeCloseTo(Math.floor((1026.5 / (1172 * 1.0591)) * 100) / 100, 2);
  });
});
