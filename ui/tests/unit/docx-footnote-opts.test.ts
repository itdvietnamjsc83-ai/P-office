/** Chú thích cuối trang đặt ở chân từng trang như Word (23/12/2026, E-HSMT): đọc tùy chọn w:footnotePr của tài liệu và của từng
    section (đánh số lại mỗi trang/section, kiểu số), cỡ chữ kiểu Footnote Text; đoạn trống cuối chú thích vẫn chiếm một dòng. */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const ref = (id: number) => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const note = (id: number, ...ps: string[]) => `<w:footnote w:id="${id}">${ps.map((t, i) => `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>${i === 0 ? '<w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>' : ''}${t ? `<w:r><w:t>${t}</w:t></w:r>` : ''}</w:p>`).join('')}</w:footnote>`;
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/>';

async function makeDocx(body: string, settings: string, notes: string, fnStyle = '<w:rPr><w:sz w:val="18"/></w:rPr>'): Promise<Uint8Array> {
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}officeDocument" Target="word/document.xml"/></Relationships>`);
  z.file('word/_rels/document.xml.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RT}styles" Target="styles.xml"/><Relationship Id="rId2" Type="${RT}settings" Target="settings.xml"/><Relationship Id="rId3" Type="${RT}footnotes" Target="footnotes.xml"/></Relationships>`);
  z.file('word/styles.xml', `<?xml version="1.0"?><w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="24"/></w:rPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/>${fnStyle}</w:style></w:styles>`);
  z.file('word/settings.xml', `<?xml version="1.0"?><w:settings ${W}>${settings}</w:settings>`);
  z.file('word/footnotes.xml', `<?xml version="1.0"?><w:footnotes ${W}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>${notes}</w:footnotes>`);
  z.file('word/document.xml', `<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>`);
  return z.generateAsync({ type: 'uint8array' });
}

describe('Tùy chọn chú thích cuối trang của tệp DOCX', () => {
  it('đánh số lại mỗi trang ở settings, section giữa đổi kiểu số, section cuối đánh lại theo section; cỡ chữ theo kiểu Footnote Text', async () => {
    const d = await readDocx(await makeDocx(
      `<w:p><w:r><w:t>Phần một</w:t></w:r>${ref(1)}<w:pPr><w:sectPr>${PG}</w:sectPr></w:pPr></w:p>`
      + `<w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="chicago"/><w:numRestart w:val="eachPage"/></w:footnotePr>${PG}</w:sectPr></w:pPr><w:r><w:t>Phần hai</w:t></w:r>${ref(2)}</w:p>`
      + `<w:p><w:r><w:t>Phần ba</w:t></w:r></w:p><w:sectPr><w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr>${PG}</w:sectPr>`,
      '<w:footnotePr><w:numRestart w:val="eachPage"/><w:footnote w:id="-1"/></w:footnotePr>',
      note(1, 'Chú thích một') + note(2, 'Chú thích hai')));
    expect(d.footnotes).toEqual(['Chú thích một', 'Chú thích hai']);
    expect(d.fnOpts).toEqual({ size: 9, fmt: 'decimal', restart: 'page', secs: [{ fmt: undefined, restart: undefined }, { fmt: 'chicago', restart: 'page' }, { fmt: undefined, restart: 'sect' }] });
  });
  it('không ghi gì: đánh số liên tục, kiểu 1 2 3, cỡ 10; tệp không có chú thích thì không có tùy chọn', async () => {
    const d = await readDocx(await makeDocx(`<w:p><w:r><w:t>Chữ</w:t></w:r>${ref(1)}</w:p><w:sectPr>${PG}</w:sectPr>`, '', note(1, 'Một'), ''));
    expect(d.fnOpts).toEqual({ size: 12, fmt: 'decimal', restart: 'cont', secs: [{ fmt: undefined, restart: undefined }] });
    const e = await readDocx(await makeDocx(`<w:p><w:r><w:t>Chữ</w:t></w:r></w:p><w:sectPr>${PG}</w:sectPr>`, '', '', ''));
    expect(e.fnOpts).toBeUndefined();
  });
  it('đoạn trống ở cuối chú thích giữ lại (một dòng trống ở chân trang như Word); dấu cách thừa đầu/cuối thì bỏ', async () => {
    const d = await readDocx(await makeDocx(`<w:p><w:r><w:t>Chữ</w:t></w:r>${ref(1)}${ref(2)}</w:p><w:sectPr>${PG}</w:sectPr>`, '', note(1, 'Có đoạn trống cuối', '') + note(2, 'Hai đoạn', 'liền nhau ')));
    expect(d.footnotes).toEqual(['Có đoạn trống cuối\n', 'Hai đoạn\nliền nhau']);
  });
});
