/** Định dạng mặc định của cột (<col style>): tệp dự toán của người dùng (23/12/2026) ghi phông, căn lề cho cả cột, kể cả một đoạn "cột 7 đến cột cuối".
    Trước đây P.Office bỏ qua khi đọc và ghi đoạn cuối thành 2.000 dòng <col>. */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { colStyleOf, cellOrCol } from '../../src/apps/sheet/model';
import { shiftSheet } from '../../src/apps/sheet/shift';

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
async function make(): Promise<ArrayBuffer> {
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  z.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  z.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`);
  z.file('xl/workbook.xml', `<?xml version="1.0"?><workbook ${NS}><sheets><sheet name="DT" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  z.file('xl/styles.xml', `<?xml version="1.0"?><styleSheet ${NS}><fonts count="3"><font><sz val="10"/><name val="Arial"/></font><font><sz val="13"/><name val="Times New Roman"/></font><font><b/><sz val="12"/><name val="Times New Roman"/></font></fonts>`
    + '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    + '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" wrapText="1"/></xf><xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs></styleSheet>');
  z.file('xl/worksheets/sheet1.xml', `<?xml version="1.0"?><worksheet ${NS}><sheetFormatPr defaultRowHeight="12.75"/><cols><col min="1" max="1" width="7.140625" style="1" customWidth="1"/><col min="2" max="2" width="38.140625" style="1" customWidth="1"/><col min="3" max="3" width="9.140625" style="1"/><col min="7" max="16384" width="9.140625" style="2"/></cols>`
    + '<sheetData><row r="1"><c r="A1" s="2" t="inlineStr"><is><t>STT</t></is></c><c r="D1" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>');
  return toBuf(await z.generateAsync({ type: 'uint8array' }));
}
const colsOf = async (u: Uint8Array) => (await (await JSZip.loadAsync(u)).file('xl/worksheets/sheet1.xml')!.async('string')).match(/<cols>.*?<\/cols>/)?.[0] ?? '';

describe('XLSX: định dạng mặc định của cột', () => {
  it('đọc thành các đoạn cột; ô trống lấy định dạng của cột, ô đã có giữ định dạng riêng', async () => {
    const f = await readXlsx(await make()); const sd = f.book[0];
    expect(sd.colFmt?.map((x) => [x.c0, x.c1])).toEqual([[0, 2], [6, 16383]]);
    expect(colStyleOf(sd, 1)).toMatchObject({ font: 'Times New Roman', size: 13, align: 'center', wrap: true });
    expect(colStyleOf(sd, 3)).toBeUndefined();
    expect(colStyleOf(sd, 9000)).toMatchObject({ b: true, fill: '#FFFF00' });
    expect(cellOrCol(sd, 'B5', 1).s).toMatchObject({ size: 13, align: 'center' }); // nhập vào ô trống: theo cột
    expect(cellOrCol(sd, 'A1', 0).s).toMatchObject({ b: true, size: 12 }); // ô đã có: theo ô
    expect(cellOrCol(sd, 'D9', 3).s).toBeUndefined();
  });

  it('ghi lại <col style> gọn theo đoạn (không tách "cột 7 đến hết" thành hàng nghìn dòng), mở lại vẫn đủ', async () => {
    const f = await readXlsx(await make());
    const out = await writeXlsx(f.book, { names: f.names, active: f.active, keep: f.keep });
    const cols = await colsOf(out);
    expect((cols.match(/<col /g) ?? []).length).toBeLessThanOrEqual(4);
    expect(cols).toMatch(/<col min="1" max="1" width="7\.140625" customWidth="1" style="\d+"\/>/);
    expect(cols).toMatch(/<col min="7" max="16384" width="[\d.]+" style="\d+"\/>/);
    const g = (await readXlsx(toBuf(out))).book[0];
    expect(g.colFmt?.map((x) => [x.c0, x.c1])).toEqual([[0, 2], [6, 16383]]);
    expect(colStyleOf(g, 2)).toMatchObject({ font: 'Times New Roman', size: 13, align: 'center', wrap: true });
    expect(colStyleOf(g, 6)).toMatchObject({ b: true, fill: '#FFFF00' });
    expect(Object.keys(g.colW ?? {}).length).toBeLessThanOrEqual(2);
  });

  it('chèn, xóa cột: đoạn định dạng dời và giãn theo', async () => {
    const sd = (await readXlsx(await make())).book[0];
    shiftSheet(sd, 'col', 1, 2); // chèn 2 cột trước B
    expect(sd.colFmt?.map((x) => [x.c0, x.c1])).toEqual([[0, 4], [8, 16383]]);
    shiftSheet(sd, 'col', 0, -5); // xóa A:E
    expect(sd.colFmt?.map((x) => [x.c0, x.c1])).toEqual([[3, 16378]]);
  });
});
