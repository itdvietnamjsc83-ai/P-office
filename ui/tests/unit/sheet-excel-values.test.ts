// Góp ý 18/12/2026 12:27: sổ dự toán mở ở Excel đúng giá trị, mở ở P.Office sai.
// Nguyên nhân: công thức dùng chung (<f t="shared" ref="E6:E19" si="0">D6-C6</f>, các ô sau chỉ ghi <f t="shared" si="0"/>)
// không dời theo từng ô → cả cột tính như ô đầu. Kèm theo: công thức trả ô trống phải ra 0; số ghép chữ dùng dấu phẩy
// thập phân và mã định dạng trong TEXT theo Excel tiếng Việt.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { readXlsx } from '../../src/apps/sheet/xlsx';
import { getValue, parseAddr, type Book } from '../../src/apps/formula';
import { cellsExtent } from '../../src/apps/sheet/model';

const CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>';
const ROOT = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
const WB = '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Dự toán" sheetId="1" r:id="rId1"/></sheets></workbook>';
const WBR = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>';
const c = (a: string, inner: string, t = '') => `<c r="${a}"${t ? ` t="${t}"` : ''}>${inner}</c>`;
const rows = [
  [c('C1', '<v>100</v>'), c('D1', '<v>150</v>'), c('E1', '<f t="shared" ref="E1:E4" si="0">D1-C1</f><v>50</v>'), c('F1', '<f t="shared" ref="F1:G2" si="1">$D1*2+E$1</f><v>350</v>'), c('G1', '<f t="shared" si="1"/><v>650</v>')],
  [c('C2', '<v>10</v>'), c('D2', '<v>40</v>'), c('E2', '<f t="shared" si="0"/><v>30</v>'), c('F2', '<f t="shared" si="1"/><v>130</v>'), c('G2', '<f t="shared" si="1"/><v>430</v>')],
  [c('C3', '<v>5</v>'), c('D3', '<v>2</v>'), c('E3', '<f t="shared" si="0"/><v>-3</v>'), c('H3', '<f>IF(D3&gt;1,$N3,1)</f><v>0</v>'), c('I3', '<f>IF(D3&gt;1,"",1)</f><v></v>', 'str')],
  [c('C4', '<v>0.956</v>'), c('E4', '<f t="shared" si="0"/><v>-0.956</v>'), c('F4', '<f>CONCATENATE("(Gpc+Gdv)*",C4,"%")</f><v>(Gpc+Gdv)*0,956%</v>', 'str'), c('G4', '<f>TEXT(0.1439,"0.0%")</f><v>14%</v>', 'str'), c('H4', '<f>TEXT(1234.5,"#.##0,0")</f><v>1.234,5</v>', 'str'), c('I4', '<f>VALUE(C4&amp;"")*1000</f><v>956</v>')],
];
const SHEET = `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.map((r, i) => `<row r="${i + 1}">${r.join('')}</row>`).join('')}</sheetData></worksheet>`;

describe('Giá trị công thức như Excel (tệp dự toán thật)', () => {
  it('công thức dùng chung dời theo từng ô; ô trống → 0; số thành chữ, TEXT theo Excel tiếng Việt – khớp giá trị Excel lưu trong tệp', async () => {
    const z = new JSZip();
    z.file('[Content_Types].xml', CT); z.file('_rels/.rels', ROOT); z.file('xl/workbook.xml', WB); z.file('xl/_rels/workbook.xml.rels', WBR); z.file('xl/worksheets/sheet1.xml', SHEET);
    const u = await z.generateAsync({ type: 'uint8array' });
    const x = await readXlsx(u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer);
    const s = x.book[0];
    expect(s.cells.E3.v).toBe('=D3-C3');
    expect(s.cells.G2.v).toBe('=$D2*2+F$1');
    const fc = Object.keys(s.cells).filter((a) => s.cells[a].v.startsWith('=')).sort((a, b) => parseAddr(a)![0] - parseAddr(b)![0]);
    const api: Book = { names: [s.name], raw: (_, a) => s.cells[a]?.v ?? '', formulas: () => fc, extent: () => cellsExtent(s.cells).val };
    const bad: string[] = [];
    for (const a of fc) {
      const want = s.cells[a].cv ?? '';
      const got = getValue(api, 0, a);
      const ok = typeof got === 'number' ? Math.abs(got - Number(want)) < 1e-9 && want !== '' : String(got) === want;
      if (!ok) bad.push(`${a} ${s.cells[a].v}: Excel=${want} P.Office=${String(got)}`);
    }
    expect(bad).toEqual([]);
  });
});
