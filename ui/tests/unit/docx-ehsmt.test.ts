/** Quy tắc đọc DOCX rút ra khi đối chiếu E-HSMT/Phụ lục 3 với PDF Word (23/12/2026):
    đoạn kiểu thường đặt riêng cấp dàn ý không phải đề mục Heading n; bảng nổi rộng gần hết vùng chữ không thả nổi; w:hideMark giữ ở ô */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { styleOfEl } from '../../src/apps/writer/styles';
import { headNumCss, HEAD_NUMS, stampHeadNums } from '../../src/apps/writer/textfmt';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const tbl = (tblPr: string, cells: string[]) => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${cells.map(() => '<w:gridCol w:w="2000"/>').join('')}</w:tblGrid><w:tr>${cells.join('')}</w:tr></w:tbl>`;
const tc = (tcPr: string, ...ps: string[]) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${ps.map((t) => `<w:p>${t ? `<w:r><w:t>${t}</w:t></w:r>` : ''}</w:p>`).join('')}</w:tc>`;

async function makeDocx(body: string): Promise<Uint8Array> {
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/_rels/document.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  z.file('word/styles.xml', `<?xml version="1.0"?><w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="28"/></w:rPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="Heading8"><w:name w:val="heading 8"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:outlineLvl w:val="7"/></w:pPr><w:rPr><w:sz w:val="56"/></w:rPr></w:style></w:styles>`);
  z.file('word/document.xml', `<?xml version="1.0"?><w:document ${W}><w:body>${body}`
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>');
  return z.generateAsync({ type: 'uint8array' });
}
const dom = (html: string) => { const d = document.createElement('div'); d.className = 'ed'; d.innerHTML = html; return d; };

describe('Quy tắc đọc DOCX từ E-HSMT', () => {
  it('đoạn kiểu thường đặt riêng cấp dàn ý: có cấp (dẫn hướng, mục lục) nhưng không thành Heading n, không mang số đề mục', async () => {
    const d = await readDocx(await makeDocx(
      '<w:p><w:pPr><w:outlineLvl w:val="7"/></w:pPr><w:r><w:t>5.4. Đoạn thường có cấp dàn ý</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Heading8"/></w:pPr><w:r><w:t>Đề mục cấp 8 thật</w:t></w:r></w:p>'));
    const ed = dom(d.html);
    const [plain, real] = Array.from(ed.querySelectorAll<HTMLElement>('p'));
    expect(plain.dataset.outline).toBe('8');
    expect(plain.dataset.olp).toBe('1');
    expect(styleOfEl(plain)).toBe('Normal');
    expect(real.dataset.outline).toBe('8');
    expect(real.dataset.olp).toBeUndefined();
    expect(styleOfEl(real)).toBe('Heading8');
    // số đề mục: chỉ đề mục thật được đánh số và được đếm
    stampHeadNums(ed, HEAD_NUMS[0]);
    expect(plain.dataset.hn).toBeUndefined();
    expect(real.dataset.hn).toBeTruthy();
    expect(headNumCss(HEAD_NUMS[0])).not.toMatch(/\[data-outline="8"\]\)/); // quy tắc số/thụt lề đề mục loại đoạn data-olp
  });

  it('bảng nổi: rộng gần hết vùng chữ thì không thả nổi (đoạn sau nằm dưới bảng), hẹp thì thả nổi', async () => {
    const pp = '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpX="-10" w:tblpY="1"/>';
    const d = await readDocx(await makeDocx(
      tbl(pp + '<w:tblW w:w="5003" w:type="pct"/>', [tc('', 'rộng')]) + '<w:p/>'
      + tbl(pp + '<w:tblW w:w="3000" w:type="dxa"/>', [tc('', 'hẹp')]) + '<w:p><w:r><w:t>chữ bên cạnh</w:t></w:r></w:p>'));
    const [wide, narrow] = Array.from(dom(d.html).querySelectorAll<HTMLElement>('table'));
    expect(wide.dataset.float).toBe('1'); // vẫn là bảng nổi khi lưu lại
    expect(wide.style.float).toBe('');
    expect(narrow.style.float).toBe('left');
  });

  it('w:hideMark của ô được giữ (data-hm) để đoạn trống cuối ô không tính vào chiều cao hàng', async () => {
    const d = await readDocx(await makeDocx(tbl('<w:tblW w:w="4000" w:type="dxa"/>', [tc('<w:hideMark/>', 'Danh mục', 'hàng hóa', ''), tc('', 'Thông số')])));
    const tds = Array.from(dom(d.html).querySelectorAll<HTMLElement>('td'));
    expect(tds[0].dataset.hm).toBe('1');
    expect(tds[1].dataset.hm).toBeUndefined();
  });
});
