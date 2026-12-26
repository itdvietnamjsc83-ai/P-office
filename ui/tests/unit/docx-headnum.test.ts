/** Đề mục đánh số theo danh sách nối LỆCH cấp (tệp BCĐXCT: Heading 2 ↔ cấp 1 "%1.", Heading 1 không số) và đề mục tự đặt numPr
    trỏ danh sách riêng – phải hiện số như Word, không biến thành Đánh số đề mục của Writer */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { allStyles, stampStyleNums } from '../../src/apps/writer/styles';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const lvl = (i: number, fmt: string, text: string, start = 1, ps = '') => `<w:lvl w:ilvl="${i}"><w:start w:val="${start}"/><w:numFmt w:val="${fmt}"/>${ps ? `<w:pStyle w:val="${ps}"/>` : ''}<w:lvlText w:val="${text}"/></w:lvl>`;
const para = (style: string, text: string, num?: [number, number]) => `<w:p><w:pPr><w:pStyle w:val="${style}"/>${num ? `<w:numPr><w:ilvl w:val="${num[1]}"/><w:numId w:val="${num[0]}"/></w:numPr>` : ''}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

async function makeDocx(): Promise<Uint8Array> {
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/_rels/document.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>');
  // mã kiểu bản địa (Word tiếng Việt): u1/u2/u3 = heading 1/2/3
  z.file('word/styles.xml', `<?xml version="1.0"?><w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>`
    + `<w:style w:type="paragraph" w:styleId="u1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="u2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="1"/></w:pPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="u3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style></w:styles>`);
  z.file('word/numbering.xml', `<?xml version="1.0"?><w:numbering ${W}>`
    + `<w:abstractNum w:abstractNumId="0">${lvl(0, 'decimal', '%1.', 1, 'u2')}${lvl(1, 'lowerLetter', '%2.')}</w:abstractNum>`
    + `<w:abstractNum w:abstractNumId="1">${lvl(0, 'decimal', '%1.', 3)}${lvl(1, 'decimal', '%1.%2.')}</w:abstractNum>`
    + `<w:abstractNum w:abstractNumId="2">${lvl(0, 'decimal', '%1.', 6)}${lvl(1, 'decimal', '%1.%2.')}</w:abstractNum>`
    + `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num></w:numbering>`);
  z.file('word/document.xml', `<?xml version="1.0"?><w:document ${W}><w:body>`
    + para('u1', 'I. CĂN CỨ') + para('u2', 'Mục một') + para('u2', 'Mục hai') + para('u3', 'Tiểu mục', [2, 1]) + para('u3', 'Tiểu mục sau', [2, 1])
    + para('Normal', 'Mục 6.1', [3, 1]) + para('Normal', 'Mục 6.2', [3, 1]) + para('Normal', 'Chen giữa') + para('Normal', 'Mục 6.3', [3, 1])
    + para('u1', 'PHỤ LỤC') + para('u2', 'BẢNG 01', [0, 0])
    + '<w:sectPr><w:pgSz w:w="11907" w:h="16840"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1418" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>');
  return z.generateAsync({ type: 'uint8array' });
}

describe('Đánh số đề mục nối lệch cấp (BCĐXCT)', () => {
  it('Heading 2 theo danh sách của kiểu, Heading 1 không số, numId 0 tắt số, Heading 3 theo numPr riêng', async () => {
    const d = await readDocx(await makeDocx());
    expect(d.headNum).toBeNull();
    const host = document.createElement('div'); host.innerHTML = d.html;
    stampStyleNums(host, allStyles(d.styles ?? []));
    const heads = Array.from(host.querySelectorAll<HTMLElement>('h1, h2, h3')).map((h) => `${h.tagName}:${h.dataset.sn ?? ''}:${h.textContent}`);
    expect(heads).toEqual(['H1::I. CĂN CỨ', 'H2:1.:Mục một', 'H2:2.:Mục hai', 'H3:3.1.:Tiểu mục', 'H3:3.2.:Tiểu mục sau', 'H1::PHỤ LỤC', 'H2::BẢNG 01']);
    // danh sách nhiều cấp mở thẳng ở cấp 2: phần số cấp 1 = số bắt đầu (6.), bị đoạn chen giữa vẫn đánh tiếp (6.3.)
    const ols = Array.from(host.querySelectorAll<HTMLOListElement>('ol.ml-dec'));
    expect(ols.map((o) => [o.style.getPropertyValue('--pre'), o.getAttribute('start') ?? '1', o.textContent])).toEqual([['"6."', '1', 'Mục 6.1Mục 6.2'], ['"6."', '3', 'Mục 6.3']]);
    // lưu lại: đề mục 3 giữ numPr gốc, BẢNG 01 giữ numId 0, Heading 2 không ghi numPr (số theo kiểu)
    const bytes = await writeDocx({ ...d, html: host.innerHTML } as DocxModel);
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
    const ps = xml.match(/<w:p\b[\s\S]*?<\/w:p>/g)!.filter((p) => /<w:t[ >]/.test(p));
    const numOf = (t: string) => { const p = ps.find((x) => x.includes(`>${t}<`))!; return /<w:numId w:val="(\d+)"/.exec(p)?.[1] ?? '-'; };
    expect(['Mục một', 'Tiểu mục', 'BẢNG 01'].map(numOf)).toEqual(['-', '2', '0']);
  });
});
