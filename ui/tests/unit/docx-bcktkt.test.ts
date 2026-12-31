/** Quy tắc rút ra khi so BC KTKT với PDF Word (23/12/2026): điểm dừng tab cộng dồn theo chuỗi kiểu, vị trí chữ sau số đề mục khi kiểu tự
    ghi thụt lề, cỡ chữ riêng của số đề mục, ô chân trang chỉ có dấu cách, đoạn bật contextualSpacing kề đoạn cùng kiểu không bật */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { headNumCss } from '../../src/apps/writer/textfmt';
import { markCtxNeighbors, markTbClear, syncCspRules } from '../../src/apps/writer/layout';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function makeDocx(o: { styles?: string; normal?: string; body: string; numbering?: string; footer?: string }): Promise<Uint8Array> {
  const z = new JSZip();
  const ov = (n: string, t: string) => `<Override PartName="/word/${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${t}+xml"/>`;
  z.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${ov('document', 'document.main')}${ov('styles', 'styles')}${o.numbering ? ov('numbering', 'numbering') : ''}${o.footer ? ov('footer1', 'footer') : ''}</Types>`);
  z.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  z.file('word/_rels/document.xml.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>${o.numbering ? `<Relationship Id="rId2" Type="${REL}/numbering" Target="numbering.xml"/>` : ''}${o.footer ? `<Relationship Id="rId3" Type="${REL}/footer" Target="footer1.xml"/>` : ''}</Relationships>`);
  z.file('word/styles.xml', `<?xml version="1.0"?><w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${o.normal ?? ''}<w:rPr><w:sz w:val="26"/></w:rPr></w:style>${o.styles ?? ''}</w:styles>`);
  if (o.numbering) z.file('word/numbering.xml', `<?xml version="1.0"?><w:numbering ${W}>${o.numbering}</w:numbering>`);
  if (o.footer) z.file('word/footer1.xml', `<?xml version="1.0"?><w:ftr ${W}>${o.footer}</w:ftr>`);
  z.file('word/document.xml', `<?xml version="1.0"?><w:document ${W}><w:body>${o.body}<w:sectPr>${o.footer ? '<w:footerReference w:type="default" r:id="rId3"/>' : ''}`
    + '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>');
  return z.generateAsync({ type: 'uint8array' });
}
const dom = (html: string) => { const d = document.createElement('div'); d.className = 'ed'; d.innerHTML = html; return d; };
const tabsOf = (el: Element | null) => (JSON.parse(el?.getAttribute('data-tabs') ?? '[]') as { pos: number }[]).map((t) => Math.round(t.pos * 100) / 100);

describe('Quy tắc đọc DOCX từ BC KTKT', () => {
  it('đoạn có chữ mà dấu đoạn ẩn nối liền vào đoạn sau (E-HSMT trang 57), kèm dấu giữ w:pPr gốc để lưu tách lại', async () => {
    const d = await readDocx(await makeDocx({
      body: '<w:p><w:pPr><w:ind w:firstLine="709"/><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:t>gói thầu này.</w:t></w:r></w:p>'
        + '<w:p><w:pPr><w:ind w:firstLine="709"/></w:pPr><w:r><w:t>- Ví dụ 2</w:t></w:r></w:p>'
        + '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p><w:p><w:r><w:t>sau</w:t></w:r></w:p>',
    }));
    const ps = Array.from(dom(d.html).querySelectorAll('p'));
    expect(ps.map((x) => x.textContent)).toEqual(['gói thầu này.- Ví dụ 2', '', 'sau']);
    expect(ps[0].querySelector('.hpm')!.getAttribute('data-ppr')).toContain('<w:vanish/>');
    expect(ps[0].hasAttribute('data-ox')).toBe(false);
  });
  it('khoảng cách "Tự động" của kiểu Normal (Web) = 14 pt; đoạn tắt Tự động dùng lại số ghi sẵn (Tập 2 trang 113)', async () => {
    const d = await readDocx(await makeDocx({
      styles: '<w:style w:type="paragraph" w:styleId="NormalWeb"><w:name w:val="Normal (Web)"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/></w:pPr></w:style>',
      body: '<w:p><w:pPr><w:pStyle w:val="NormalWeb"/></w:pPr><w:r><w:t>tự động</w:t></w:r></w:p>'
        + '<w:p><w:pPr><w:pStyle w:val="NormalWeb"/><w:spacing w:before="120" w:beforeAutospacing="0" w:afterAutospacing="0"/></w:pPr><w:r><w:t>tắt</w:t></w:r></w:p>',
    }));
    const [a, b] = Array.from(dom(d.html).querySelectorAll('p'));
    expect([a.style.marginTop, a.style.marginBottom, a.getAttribute('data-asp')]).toEqual(['14pt', '14pt', 'b5 a5']);
    expect([b.style.marginTop, b.style.marginBottom, b.getAttribute('data-asp')]).toEqual(['6pt', '5pt', null]);
  });
  it('bảng rộng 100 % có viền 0,5 pt: bù 0,33 px bề rộng (viền vẽ 1 px), lề trái ô không cộng dung sai (E-HSMT trang 156)', async () => {
    const tbl = (w: string, sz: number) => `<w:tbl><w:tblPr><w:tblW w:w="${w === 'pct' ? 5000 : 4000}" w:type="${w}"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((k) => `<w:${k} w:val="single" w:sz="${sz}" w:space="0" w:color="auto"/>`).join('')}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>ô</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>`;
    const d = await readDocx(await makeDocx({ body: tbl('pct', 4) + tbl('dxa', 4) + tbl('pct', 8) }));
    const ts = Array.from(dom(d.html).querySelectorAll('table'));
    expect(ts.map((t) => t.style.getPropertyValue('--wfix'))).toEqual(['0.33px', '', '']);
    expect(ts[0].style.width).toBe('100%');
    expect(ts[0].style.getPropertyValue('--cm')).toBe('0pt max(0px, 5.4pt - .5px + .03px) 0pt max(0px, 5.4pt - .5px)');
  });
  it('điểm dừng tab của Normal áp cho đoạn không ghi kiểu; kiểu con cộng thêm và gỡ bằng "clear"', async () => {
    const d = await readDocx(await makeDocx({
      normal: '<w:pPr><w:tabs><w:tab w:val="left" w:pos="567"/><w:tab w:val="left" w:pos="851"/><w:tab w:val="left" w:pos="1134"/></w:tabs></w:pPr>',
      styles: '<w:style w:type="paragraph" w:styleId="Con"><w:name w:val="Con"/><w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="clear" w:pos="851"/><w:tab w:val="left" w:pos="426"/></w:tabs></w:pPr></w:style>',
      body: '<w:p><w:r><w:tab/><w:t>không ghi kiểu</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Con"/></w:pPr><w:r><w:t>kiểu con</w:t></w:r></w:p>'
        + '<w:p><w:pPr><w:tabs><w:tab w:val="clear" w:pos="567"/><w:tab w:val="clear" w:pos="851"/><w:tab w:val="clear" w:pos="1134"/></w:tabs></w:pPr><w:r><w:t>gỡ hết</w:t></w:r></w:p>',
    }));
    const [a, b, c] = Array.from(dom(d.html).querySelectorAll('p'));
    expect(tabsOf(a)).toEqual([1, 1.5, 2]); // 851 twip = 1,5011 cm: vị trí giữ đúng tới 1 twip
    expect(tabsOf(b)).toEqual([0.75, 1, 2]);
    expect(c.hasAttribute('data-tabs')).toBe(false);
  });

  it('đề mục đánh số: kiểu tự ghi thụt lề thì chữ theo điểm dừng tab (không thụt treo của cấp); số mang cỡ chữ riêng', async () => {
    const lvl = (i: number, text: string, ind: string) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading${i + 1}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr>${ind}</w:pPr><w:rPr><w:sz w:val="28"/></w:rPr></w:lvl>`;
    const hs = (i: number, extra: string) => `<w:style w:type="paragraph" w:styleId="Heading${i + 1}"><w:name w:val="heading ${i + 1}"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="${i}"/><w:numId w:val="1"/></w:numPr>${extra}<w:outlineLvl w:val="${i}"/></w:pPr></w:style>`;
    const d = await readDocx(await makeDocx({
      styles: hs(0, '') + hs(1, '') + hs(2, '<w:ind w:left="0" w:firstLine="0"/>'),
      numbering: `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>${lvl(0, '%1.', '<w:ind w:left="360" w:hanging="360"/>')}${lvl(1, '%1.%2.', '<w:ind w:left="720" w:hanging="720"/>')}${lvl(2, '%1.%2.%3.', '<w:ind w:left="1363" w:hanging="1080"/>')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`,
      body: '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Một</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Hai</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>Ba</w:t></w:r></w:p>',
    }));
    const lv = d.headNum!.lv;
    expect(lv[1]).toMatchObject({ at: 0, gap: 1.27, sz: 14 }); // thụt treo của cấp: chữ cách số đúng 720 twip
    expect(lv[1].tab).toBeUndefined();
    expect(lv[2]).toMatchObject({ at: 0, tab: true, sz: 14 }); // kiểu Heading 3 ghi ind 0/0: thắng 1363/1080 của cấp
    expect(lv[2].gap).toBeUndefined();
    const css = headNumCss(d.headNum!);
    expect(css).toMatch(/\[data-outline="3"\][^{]*\[data-hn\][^{]*::before\{[^}]*min-width:var\(--hnt, 0px\)[^}]*font-size:14pt;line-height:0/);
    expect(css).toMatch(/\[data-outline="2"\][^{]*\[data-hn\][^{]*::before\{[^}]*min-width:var\(--hnt, 1\.27cm\)[^}]*margin-right:0/);
    expect(css).toMatch(/\[data-hn\]\{padding-top:max\(0px, calc\(\(14pt - 1em\) \* \.95\)\)\}/); // dòng nới lên trên theo cỡ của số
  });

  it('chân trang: ô chỉ có dấu cách giữa hai dấu tab coi như trống (ô trái dùng cả bề ngang)', async () => {
    const d = await readDocx(await makeDocx({
      body: '<w:p><w:r><w:t>thân</w:t></w:r></w:p>',
      footer: '<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4536"/><w:tab w:val="left" w:pos="8205"/></w:tabs><w:spacing w:before="60"/></w:pPr><w:r><w:t>Trụ sở: một dòng địa chỉ dài</w:t></w:r></w:p>'
        + '<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4536"/><w:tab w:val="left" w:pos="8205"/></w:tabs></w:pPr><w:r><w:t xml:space="preserve">Điện thoại   </w:t></w:r><w:r><w:tab/></w:r><w:r><w:t xml:space="preserve">  </w:t></w:r><w:r><w:tab/></w:r><w:r><w:t xml:space="preserve">   </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
    }));
    const [l, m, r] = d.hf!.def.ftr;
    expect(l).toContain('Trụ sở');
    expect(l).toContain('class="hl"'); // dựng từng dòng
    expect(m).toBe('');
    expect(r).toContain('PAGE');
  });
});

describe('Đoạn bật contextualSpacing kề đoạn cùng kiểu không bật', () => {
  it('đánh dấu bỏ khoảng cách ở cả hai bên; đoạn trong bảng đứng trước không bị đánh dấu; đoạn khác kiểu thì không', () => {
    const ed = dom('<table><tbody><tr><td><p id="c">ô</p></td></tr></tbody></table><ul><li id="e" data-csp="1">mục</li></ul><p id="q">đoạn Normal</p><p id="k" data-ps="Khac">kiểu khác</p><p id="e2" data-csp="1">bật</p><p id="h" data-outline="2">đề mục</p>');
    document.body.appendChild(ed);
    markCtxNeighbors(ed);
    const z = (id: string) => ed.querySelector('#' + id)!.getAttribute('data-cspz');
    expect(z('e')).toBe('b t');
    expect(z('q')).toBe('t');
    expect(z('c')).toBeNull();
    expect(z('k')).toBeNull();
    expect(z('e2')).toBeNull();
    ed.querySelector('#q')!.remove(); // sửa tài liệu: đoạn kề không còn → gỡ dấu
    markCtxNeighbors(ed);
    expect(z('e')).toBe('t');
    ed.remove();
  });
});

describe('Trang bìa BC KTKT', () => {
  it('đoạn kết thúc bằng xuống dòng mềm có thêm một dòng trống (Word đặt dấu đoạn ở dòng mới)', async () => {
    const d = await readDocx(await makeDocx({ body: '<w:p><w:r><w:br w:type="textWrapping" w:clear="all"/></w:r></w:p><w:p><w:r><w:t>chữ</w:t><w:br/></w:r></w:p><w:p><w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r></w:p>' }));
    const [a, b, c] = Array.from(dom(d.html).querySelectorAll('p'));
    expect(a.querySelectorAll('br').length).toBe(2);
    expect(b.querySelectorAll('br').length).toBe(2);
    expect(c.querySelectorAll('br').length).toBe(1); // xuống dòng giữa đoạn: giữ nguyên
  });

  it('đoạn trống ngay sau đoạn chỉ có ảnh "Trên và dưới" lệch xuống bị đẩy xuống dưới ảnh', () => {
    const ed = dom('<p id="a"><img style="float:left;clear:both;margin:38px 0 0 237px;shape-outside:inset(38px 0 0 0)"><br></p><p id="b"><br></p><p id="c">chữ</p>'
      + '<p id="d"><span class="kobj" style="float:left;clear:both;shape-outside:inset(20px 0 0 0)">Ảnh</span><br></p><p id="e">có chữ</p>');
    document.body.appendChild(ed);
    markTbClear(ed);
    const z = (id: string) => ed.querySelector('#' + id)!.hasAttribute('data-tbc');
    expect([z('b'), z('c'), z('e')]).toEqual([true, false, false]);
    ed.querySelector('#a')!.remove(); markTbClear(ed);
    expect(z('b')).toBe(false);
    ed.remove();
  });
  it('đoạn thường ngay sau mục cuối của danh sách cùng kiểu bật contextualSpacing không có khoảng cách trên (Phụ lục 3 trang 17)', () => {
    const ed = dom('<ol><li data-csp="ListParagraph">Đề mục</li></ol><p data-csp="ListParagraph">(Để tham chiếu)</p>');
    document.body.appendChild(ed);
    (globalThis as { CSS?: unknown }).CSS ??= { escape: (x: string) => x }; // môi trường kiểm thử không có CSS.escape
    syncCspRules(ed);
    const css = document.getElementById('po-csp-rules')!.textContent!;
    expect(css).toContain('.ed :is(ul,ol):has(> li[data-csp="ListParagraph"]:last-child) + p[data-csp="ListParagraph"]:not([data-push]){margin-top:0!important}');
    ed.remove();
  });
});
