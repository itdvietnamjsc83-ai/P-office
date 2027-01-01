/** Quy tắc đọc DOCX rút ra khi so chỗ xuống dòng của E-HSMT với PDF Word (23/12/2026):
    w:spacing val="0" đặt lại độ co chữ của kiểu; kiểu dựng sẵn bị kiểu tự tạo chiếm mã chuẩn thì đổi mã; numId 0 bỏ thụt lề đánh số của kiểu */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import { styleAliases } from '../../src/apps/writer/style-ids';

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

describe('Quy tắc đọc DOCX từ chỗ xuống dòng của E-HSMT', () => {
  it('w:spacing val="0" ghi ở khúc chữ đặt lại độ co chữ của kiểu; không ghi thì theo kiểu', async () => {
    const d = await readDocx(await makeDocx(
      '<w:style w:type="paragraph" w:styleId="Co"><w:name w:val="Sub-Clause Text"/><w:basedOn w:val="Normal"/><w:rPr><w:spacing w:val="-4"/></w:rPr></w:style>',
      '<w:p><w:pPr><w:pStyle w:val="Co"/></w:pPr><w:r><w:t xml:space="preserve">theo kiểu </w:t></w:r><w:r><w:rPr><w:spacing w:val="0"/></w:rPr><w:t>đặt lại</w:t></w:r><w:r><w:rPr><w:spacing w:val="10"/></w:rPr><w:t>giãn</w:t></w:r></w:p>'));
    const spans = Array.from(dom(d.html).querySelectorAll<HTMLElement>('p span')).filter((s) => s.style.letterSpacing);
    const by = (t: string) => spans.find((s) => s.textContent === t)?.style.letterSpacing;
    expect(by('đặt lại')).toBe('0pt');
    expect(by('giãn')).toBe('0.5pt');
    expect(spans.some((s) => s.textContent === 'theo kiểu ')).toBe(false);
  });

  it('kiểu dựng sẵn mang mã lạ, mã chuẩn bị kiểu tự tạo chiếm: hai kiểu đổi mã cho nhau', () => {
    const m = styleAliases([{ id: 'Normal', name: 'Normal' }, { id: 'Heading3', name: '*Heading 3' }, { id: 'Heading30', name: 'heading 3' }, { id: 'Heading1', name: 'heading 1' }]);
    expect(m.get('Heading30')).toBe('Heading3');
    expect(m.get('Heading3')).toBe('Heading30');
    expect(m.has('Heading1')).toBe(false);
    // phép đổi là song ánh: không hai mã nào cùng về một mã
    expect(new Set(m.values()).size).toBe(m.size);
    // mã chuẩn thuộc một kiểu dựng sẵn khác thì không đổi
    const k = styleAliases([{ id: 'Heading2', name: 'heading 2' }, { id: 'H2x', name: 'heading 2' }]);
    expect(k.has('H2x')).toBe(false);
    // mã chuẩn còn trống: đổi một chiều như trước
    const f = styleAliases([{ id: 'berschrift1', name: 'heading 1' }]);
    expect(f.get('berschrift1')).toBe('Heading1');
  });

  it('hai kiểu đổi mã: lưu lại, đoạn không sửa lẫn đoạn đã sửa vẫn trỏ đúng kiểu của tệp', async () => {
    const st = '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="*Heading 3"/><w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI"/></w:rPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Heading30"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>';
    const d = await readDocx(await makeDocx(st,
      '<w:p><w:pPr><w:pStyle w:val="Heading30"/></w:pPr><w:r><w:t>Đề mục cấp ba</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Heading30"/></w:pPr><w:r><w:t>Đề mục sẽ sửa</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>Đoạn kiểu tự tạo</w:t></w:r></w:p>'));
    const ed = dom(d.html);
    expect(ed.querySelectorAll('h3').length).toBe(2); // kiểu dựng sẵn "heading 3" là đề mục cấp 3 dù mã trong tệp là Heading30
    const ref = async (m: typeof d) => {
      const z = await JSZip.loadAsync(await writeDocx(m));
      const x = await z.file('word/document.xml')!.async('string');
      const sx = await z.file('word/styles.xml')!.async('string');
      return { ps: Array.from(x.matchAll(/<w:pStyle w:val="([^"]+)"/g)).map((k) => k[1]), names: Object.fromEntries(Array.from(sx.matchAll(/w:styleId="([^"]+)"[^>]*><w:name w:val="([^"]+)"/g)).map((k) => [k[1], k[2]])) };
    };
    const same = await ref(d);
    expect(same.ps).toEqual(['Heading30', 'Heading30', 'Heading3']);
    expect(same.names.Heading30).toBe('heading 3');
    expect(same.names.Heading3).toBe('*Heading 3');
    const edited = await ref({ ...d, html: d.html.replace('Đề mục sẽ sửa', 'Đề mục đã sửa') });
    expect(edited.ps).toEqual(['Heading30', 'Heading30', 'Heading3']);
  });

  it('đoạn tắt đánh số (numId 0) của kiểu có đánh số: bỏ thụt trái/thụt treo của kiểu, giữ thụt lề đặt tại đoạn', async () => {
    const st = '<w:style w:type="paragraph" w:styleId="So"><w:name w:val="Sub-Clause Text"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="3"/></w:numPr><w:ind w:left="504" w:hanging="504"/></w:pPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Thut"><w:name w:val="Thụt thường"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="504" w:hanging="504"/></w:pPr></w:style>';
    const d = await readDocx(await makeDocx(st,
      '<w:p><w:pPr><w:pStyle w:val="So"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>13.1. gõ số bằng tay</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="So"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr><w:ind w:left="58"/></w:pPr><w:r><w:t>13.2. có thụt riêng</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Thut"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>kiểu không đánh số</w:t></w:r></w:p>'));
    const [a, b, c] = Array.from(dom(d.html).querySelectorAll<HTMLElement>('p'));
    const px = (v: string) => parseFloat(v) || 0;
    expect(px(a.style.marginLeft)).toBe(0);
    expect(px(a.style.textIndent)).toBe(0);
    expect(a.style.marginLeft || b.style.marginLeft).toBeTruthy();
    expect(b.style.marginLeft).toBe('2.9pt');
    expect(px(b.style.textIndent)).toBe(0);
    // kiểu không có đánh số: thụt treo của kiểu giữ nguyên (không bị đặt lại 0 tại đoạn)
    expect(c.style.textIndent).not.toBe('0pt');
  });
  it('dấu ngắt trang trong ô bảng bị bỏ qua; ngoài bảng vẫn ngắt trang', async () => {
    const d = await readDocx(await makeDocx('',
      '<w:p><w:r><w:t>trước</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>sau</w:t></w:r></w:p>'
      + '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>'
      + '<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>Chương II</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>'));
    const ed = dom(d.html);
    expect(ed.querySelectorAll(':scope > .brk[data-brk="page"]').length).toBe(1);
    expect(ed.querySelector('td .brk')).toBeNull();
    expect(ed.querySelectorAll('td p').length).toBe(1);
    expect(ed.querySelector('td p')!.textContent).toBe('Chương II');
  });

  it('chỉ số trên/dưới nằm trong span cỡ chữ (cỡ chỉ số tính theo cỡ của khúc chữ)', async () => {
    const d = await readDocx(await makeDocx('',
      '<w:p><w:r><w:t>km</w:t></w:r><w:r><w:rPr><w:sz w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>2</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>i</w:t></w:r></w:p>'));
    const ed = dom(d.html);
    const sup = ed.querySelector('sup')!, sub = ed.querySelector('sub')!;
    expect(sup.textContent).toBe('2');
    expect((sup.parentElement as HTMLElement).style.fontSize).toBe('9pt');
    expect(sup.querySelector('span')).toBeNull();
    expect(sub.textContent).toBe('i');
  });

  it('hàng bảng ẩn (w:hidden): lớp hidr, ghi lại w:hidden khi bảng bị sửa', async () => {
    const row = (trPr: string, t: string) => `<w:tr>${trPr}<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc></w:tr>`;
    const d = await readDocx(await makeDocx('',
      `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${row('', 'một')}${row('<w:trPr><w:hidden/></w:trPr>', 'ẩn')}${row('', 'ba')}</w:tbl><w:p/>`));
    const rows = Array.from(dom(d.html).querySelectorAll('tr'));
    expect(rows.map((r) => r.classList.contains('hidr'))).toEqual([false, true, false]);
    const x = await (await JSZip.loadAsync(await writeDocx({ ...d, html: d.html.replace('>một<', '>một sửa<').replace('>ẩn<', '>ẩn sửa<') }))).file('word/document.xml')!.async('string');
    const trs = x.split(/<w:tr[ >]/).slice(1);
    expect(trs.map((r) => r.includes('<w:hidden/>'))).toEqual([false, true, false]);
  });

  it('dấu cách mở đầu đoạn được giữ (dấu cách không ngắt), dấu cách giữa đoạn không đổi', async () => {
    const d = await readDocx(await makeDocx('', '<w:p><w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>[- Ký các văn bản</w:t></w:r></w:p><w:p><w:r><w:t>không có</w:t></w:r></w:p>'));
    const [a, b] = Array.from(dom(d.html).querySelectorAll('p'));
    expect(a.textContent).toBe('\u00a0[- Ký các văn bản');
    expect(b.textContent).toBe('không có');
  });

  it('bảng nổi neo theo dòng chữ có w:tblpY: lùi xuống đúng khoảng đó cộng khoảng cách sau của đoạn trước, ghi lại tblpY', async () => {
    const tb = (y: string) => `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="${y}"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>ô ${y}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
    const d = await readDocx(await makeDocx('', `<w:p><w:pPr><w:spacing w:after="120"/></w:pPr><w:r><w:t>I. Bảng</w:t></w:r></w:p>${tb('360')}<w:p/>${tb('1')}<w:p/>`));
    const [t1, t2] = Array.from(dom(d.html).querySelectorAll<HTMLElement>('table'));
    expect(t1.style.marginTop).toBe('24pt'); // 18 pt lùi + 6 pt sau của đoạn trước
    expect(t1.dataset.fy).toBe('360');
    expect(t2.style.marginTop).toBe('');
    const x = await (await JSZip.loadAsync(await writeDocx({ ...d, html: d.html.replace('>ô 360<', '>ô đã sửa<') }))).file('word/document.xml')!.async('string');
    expect(x).toMatch(/w:tblpY="360"/);
  });
  it('ngắt cột ở section một cột thành ngắt trang', async () => {
    const d = await readDocx(await makeDocx('', '<w:p><w:r><w:t>trước</w:t></w:r></w:p><w:p><w:r><w:br w:type="column"/></w:r><w:r><w:t>Mẫu số 08</w:t></w:r></w:p>'));
    const ed = dom(d.html);
    expect(ed.querySelectorAll('.brk[data-brk="page"]').length).toBe(1);
    expect(ed.querySelector('.brk')!.nextElementSibling!.textContent).toBe('Mẫu số 08');
  });
  it('giãn dòng "tối thiểu": chữ lớn hơn cỡ của kiểu thì dòng cao theo cỡ chữ thật; lưu vẫn là tối thiểu', async () => {
    const sp = '<w:pPr><w:spacing w:line="234" w:lineRule="atLeast"/></w:pPr>';
    const d = await readDocx(await makeDocx('', `<w:p>${sp}<w:r><w:rPr><w:sz w:val="36"/></w:rPr><w:t>chữ cỡ 18</w:t></w:r></w:p><w:p>${sp}<w:r><w:t>chữ cỡ của kiểu</w:t></w:r></w:p>`));
    const [a, b] = Array.from(dom(d.html).querySelectorAll<HTMLElement>('p'));
    const lh = (p: HTMLElement) => /line-height:\s*max\(([\d.]+)em, 11\.7pt\)/.exec(p.getAttribute('style') ?? '')?.[1];
    expect(+lh(a)! * (parseFloat(a.style.fontSize) || 14)).toBeGreaterThan(18 * 1.1); // dòng đơn của cỡ 18, không phải 1,2 × 14
    expect(lh(b)).toBe('1.15'); // một dòng Times = 1,15 × cỡ chữ (đo trên PDF Word)
    const x = await (await JSZip.loadAsync(await writeDocx({ ...d, html: d.html.replace('chữ cỡ 18', 'chữ đã sửa') }))).file('word/document.xml')!.async('string');
    expect(x.match(/w:line="234" w:lineRule="atLeast"/g)?.length).toBe(2);
  });
  it('bảng nổi căn giữa theo lề mà rộng hơn vùng chữ: tràn đều hai bên', async () => {
    const tbl = (w: number) => `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpXSpec="center" w:tblpY="1"/><w:tblW w:w="${w}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="${w}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>ô</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
    const d = await readDocx(await makeDocx('', `<w:p><w:r><w:t>trước</w:t></w:r></w:p>${tbl(12000)}<w:p><w:r><w:t>sau</w:t></w:r></w:p>`));
    const t = dom(d.html).querySelector<HTMLElement>('table')!;
    expect(parseFloat(t.style.marginLeft)).toBeCloseTo((9071 - 12000) / 2 / 20, 1); // vùng chữ 9071 twip
  });
});
