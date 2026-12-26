/** Tham chiếu chéo (23/12/2026): đọc trường REF / PAGEREF của Word, dấu trang bao trọn đoạn, ghi lại thành trường; tự cập nhật theo đích */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import { cleanNum, ensureAnchor, parseXrefInstr, refreshXrefs, xrefValue } from '../../src/apps/writer/xref';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

async function makeDocx(styles: string, body: string): Promise<Uint8Array> {
  const z = new JSZip();
  z.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  z.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/_rels/document.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  z.file('word/styles.xml', `<?xml version="1.0"?><w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="28"/></w:rPr></w:style>${styles}</w:styles>`);
  z.file('word/document.xml', `<?xml version="1.0"?><w:document ${W}><w:body>${body}`
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>');
  return z.generateAsync({ type: 'uint8array' });
}
const dom = (html: string) => { const d = document.createElement('div'); d.innerHTML = html; return d; };

const fld = (instr: string, res: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${res}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const BODY = '<w:p><w:bookmarkStart w:id="1" w:name="_Ref100000001"/><w:r><w:t>Phạm vi áp dụng</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
  + '<w:p><w:r><w:t xml:space="preserve">Đầu đoạn </w:t></w:r><w:bookmarkStart w:id="2" w:name="diem_a"/><w:bookmarkEnd w:id="2"/><w:r><w:t>điểm a</w:t></w:r></w:p>'
  + `<w:p><w:r><w:t xml:space="preserve">Xem </w:t></w:r>${fld('REF _Ref100000001 \\h', 'Phạm vi áp dụng')}<w:r><w:t xml:space="preserve"> mục </w:t></w:r>${fld('REF _Ref100000001 \\r \\h', '1.2')}<w:r><w:t xml:space="preserve"> trang </w:t></w:r>${fld('PAGEREF _Ref100000001 \\h', '7')}<w:r><w:t xml:space="preserve"> và </w:t></w:r>${fld('REF diem_a \\h', 'chữ Word đã lưu')}</w:p>`;

describe('Tham chiếu chéo', () => {
  it('mã trường Word → loại tham chiếu; số bỏ dấu chấm cuối', () => {
    expect(parseXrefInstr('REF _Ref1 \\h')).toEqual({ name: '_Ref1', what: 'text' });
    expect(parseXrefInstr(' REF _Ref1 \\r \\h ')).toEqual({ name: '_Ref1', what: 'num' });
    expect(parseXrefInstr('REF _Ref1 \\w \\h')?.what).toBe('num');
    expect(parseXrefInstr('REF _Ref1 \\p \\h')?.what).toBe('keep');
    expect(parseXrefInstr('PAGEREF _Toc9 \\h')).toEqual({ name: '_Toc9', what: 'page' });
    expect(parseXrefInstr('NOTEREF _Ref2 \\h')?.what).toBe('keep');
    expect(parseXrefInstr('HYPERLINK "x"')).toBeNull();
    expect(cleanNum('1.2.')).toBe('1.2'); expect(cleanNum('Bảng 3:')).toBe('Bảng 3'); expect(cleanNum('a)')).toBe('a');
  });
  it('đọc trường REF / PAGEREF thành liên kết tham chiếu, dấu trang bao trọn đoạn được đánh dấu', async () => {
    const d = await readDocx(await makeDocx('', BODY));
    const root = dom(d.html);
    const xs = Array.from(root.querySelectorAll<HTMLElement>('a.xref'));
    expect(xs.map((a) => `${a.dataset.xref}:${a.textContent}:${a.getAttribute('href')}`)).toEqual(['text:Phạm vi áp dụng:#_Ref100000001', 'num:1.2:#_Ref100000001', 'page:7:#_Ref100000001', 'text:chữ Word đã lưu:#diem_a']);
    expect(root.querySelector<HTMLElement>('a.bm[id="_Ref100000001"]')?.dataset.span).toBe('1');
    expect(root.querySelector<HTMLElement>('a.bm[id="diem_a"]')?.dataset.span).toBeUndefined();
  });
  it('chỉ mở tệp thì không đổi kết quả Word đã lưu; đích đổi thì tham chiếu đang khớp đổi theo', async () => {
    const d = await readDocx(await makeDocx('', BODY));
    const root = dom(d.html);
    const page = () => '9';
    expect(refreshXrefs(root, page)).toBe(0); // "7" khác trang tính được, "1.2" không tính được (đoạn không có số): giữ nguyên
    const xs = Array.from(root.querySelectorAll<HTMLElement>('a.xref'));
    expect(xs.map((a) => a.textContent)).toEqual(['Phạm vi áp dụng', '1.2', '7', 'chữ Word đã lưu']);
    const h = root.querySelector<HTMLElement>('a.bm[id="_Ref100000001"]')!.parentElement!;
    h.append(' mới'); h.dataset.sn = '2.1.';
    expect(refreshXrefs(root, page)).toBe(1); // chữ đề mục đang theo dõi → đổi; số và trang chưa từng khớp → chưa theo dõi
    expect(xs[0].textContent).toBe('Phạm vi áp dụng mới');
    expect(refreshXrefs(root, page, true)).toBe(2); // lệnh Cập nhật: số và trang
    expect(xs.map((a) => a.textContent)).toEqual(['Phạm vi áp dụng mới', '2.1', '9', 'chữ Word đã lưu']); // dấu trang điểm: không tính lại chữ
    h.dataset.sn = '2.2.';
    expect(refreshXrefs(root, page)).toBe(1);
    expect(xs[1].textContent).toBe('2.2');
    expect(xrefValue(root, 'khong_co', 'num', page)).toBeNull();
  });
  it('tạo neo cho đề mục: một dấu trang bao trọn đoạn, dùng lại ở lần sau', () => {
    const root = dom('<h2 data-hn="1.1.">Tên dự án</h2><p>thân</p>');
    const h = root.querySelector('h2')!;
    const id = ensureAnchor(h, root);
    expect(id).toMatch(/^_Ref\d{9}$/);
    expect(ensureAnchor(h, root)).toBe(id);
    expect(h.querySelectorAll('a.bm').length).toBe(1);
    expect(xrefValue(root, id, 'num', () => '1')).toBe('1.1');
    expect(xrefValue(root, id, 'text', () => '1')).toBe('Tên dự án');
  });
  it('lưu rồi mở lại: vẫn là trường REF / PAGEREF, dấu trang vẫn bao trọn đoạn', async () => {
    const d = await readDocx(await makeDocx('', BODY));
    const out = await writeDocx({ ...d, html: d.html.replace('>Xem <', '>Xem thêm <').replace('Xem <a', 'Xem thêm <a') });
    const xml = await (await JSZip.loadAsync(out)).file('word/document.xml')!.async('string');
    expect(xml).toMatch(/REF _Ref100000001 \\h /);
    expect(xml).toMatch(/REF _Ref100000001 \\r \\h /);
    expect(xml).toMatch(/PAGEREF _Ref100000001 \\h /);
    const m = /<w:bookmarkStart w:id="(\d+)" w:name="_Ref100000001"\/>/.exec(xml)!;
    const end = xml.indexOf(`<w:bookmarkEnd w:id="${m[1]}"/>`);
    expect(xml.slice(m.index, end).replace(/<[^>]+>/g, '')).toBe('Phạm vi áp dụng');
    const d2 = await readDocx(out);
    expect(Array.from(dom(d2.html).querySelectorAll<HTMLElement>('a.xref')).map((a) => `${a.dataset.xref}:${a.textContent}`)).toEqual(['text:Phạm vi áp dụng', 'num:1.2', 'page:7', 'text:chữ Word đã lưu']);
  });
});
