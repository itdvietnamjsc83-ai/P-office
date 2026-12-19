/* Góp ý 17/12/2026 (W25): "file gốc font gì thì khi mở trên P.o cũng vẫn giữ nguyên font đó".
   Word hiện "Times New Roman (Thân bài)" mà P.Office mở ra Cambria. Kiểm mọi cách Word gán phông cho chữ Việt:
   phông chủ đề theo ngôn ngữ (w:themeFontLang), phông theo kiểu, kế thừa kiểu, phông ghi ở run, cấp chỉ ghi eastAsia/cs,
   phông chủ đề và phông ghi tên trên cùng một cấp, tệp không ghi phông/cỡ (mặc định của Word: Times New Roman 10) –
   rồi lưu lại và mở lại vẫn đúng phông đó. */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const CT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`;
const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
const DRELS = (theme: boolean) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>${theme ? '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' : ''}</Relationships>`;
// chủ đề Office 2007–2010: tiêu đề Cambria, thân bài Calibri; chữ viết "Viet" dùng Times New Roman
const THEME = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Thai" typeface="Angsana New"/><a:font script="Viet" typeface="Times New Roman"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Thai" typeface="Cordia New"/><a:font script="Viet" typeface="Arial"/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>`;
const SETTINGS = (lang?: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${W}>${lang ? `<w:themeFontLang w:val="${lang}"/>` : ''}</w:settings>`;
const STYLES = (defaults: boolean) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${W}>${defaults ? '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="minorBidi"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:rPrDefault></w:docDefaults>' : ''}`
  + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="TenRieng"><w:name w:val="Ten rieng"/><w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="KeThua"><w:name w:val="Ke thua"/><w:basedOn w:val="TenRieng"/><w:rPr><w:rFonts w:cs="Tahoma"/><w:b/></w:rPr></w:style>'
  + '<w:style w:type="paragraph" w:customStyle="1" w:styleId="ChuDe"><w:name w:val="Chu de"/><w:basedOn w:val="TenRieng"/><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/></w:rPr></w:style>'
  + '</w:styles>';
const P = (txt: string, ps?: string, rf?: string) => `<w:p>${ps ? `<w:pPr><w:pStyle w:val="${ps}"/></w:pPr>` : ''}<w:r>${rf ? `<w:rPr><w:rFonts ${rf}/></w:rPr>` : ''}<w:t>${txt}</w:t></w:r></w:p>`;
const BODY = [
  P('Mặc định tài liệu'),
  P('Chỉ ghi eastAsia', undefined, 'w:eastAsia="SimSun"'),
  P('Chỉ ghi cs', undefined, 'w:cs="Tahoma"'),
  P('Theo kiểu Arial', 'TenRieng'),
  P('Kế thừa kiểu Arial', 'KeThua'),
  P('Kiểu dùng phông chủ đề', 'ChuDe'),
  P('Run ghi phông riêng', 'ChuDe', 'w:ascii="Courier New" w:hAnsi="Courier New" w:eastAsia="SimSun" w:cs="Courier New"'),
  P('Run ghi phông chủ đề', 'TenRieng', 'w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"'),
  P('Cùng cấp chủ đề thắng tên', undefined, 'w:ascii="Verdana" w:asciiTheme="minorHAnsi" w:hAnsi="Verdana" w:hAnsiTheme="minorHAnsi"'),
];
async function make(o: { theme?: boolean; lang?: string; defaults?: boolean }) {
  const z = new JSZip();
  z.file('[Content_Types].xml', CT); z.file('_rels/.rels', RELS);
  z.file('word/_rels/document.xml.rels', DRELS(o.theme !== false));
  z.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${BODY.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  z.file('word/styles.xml', STYLES(o.defaults !== false));
  z.file('word/settings.xml', SETTINGS(o.lang));
  if (o.theme !== false) z.file('word/theme/theme1.xml', THEME);
  return (await z.generateAsync({ type: 'uint8array' })).buffer as ArrayBuffer;
}
/** Phông có hiệu lực của chữ trong từng đoạn (phần tử chứa chữ gần nhất; không ghi gì = phông Normal của tài liệu) */
function fontsOf(html: string, base: string): string[] {
  document.body.innerHTML = `<div class="ed" style="font-family:${base}">${html}</div>`;
  return Array.from(document.querySelectorAll('.ed > p')).map((p) => {
    const t = document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode();
    let el = t?.parentElement ?? null;
    while (el && !el.style.fontFamily && !el.classList.contains('ed')) el = el.parentElement;
    return (el?.style.fontFamily || base).replace(/["']/g, '');
  });
}
const EXPECT_VI = ['Times New Roman', 'Times New Roman', 'Times New Roman', 'Georgia', 'Georgia', 'Arial', 'Courier New', 'Times New Roman', 'Arial'];

describe('Phông chữ giữ nguyên như Word (W25)', () => {
  it('chủ đề tiếng Việt (vi-VN): phông chữ viết "Viet" của chủ đề; kiểu, kế thừa, run, eastAsia/cs không đổi phông chữ Việt', async () => {
    const f = await readDocx(await make({ lang: 'vi-VN' }));
    expect(f.defaults.font).toBe('Times New Roman'); // phông tiêu đề chủ đề: Cambria, chữ Việt → Times New Roman (như Word hiện "Times New Roman (Tiêu đề)")
    expect(f.defaults.size).toBe(14);
    expect(fontsOf(f.html, f.defaults.font)).toEqual(EXPECT_VI);
  });
  it('lưu lại rồi mở lại: mọi đoạn vẫn đúng phông', async () => {
    const f = await readDocx(await make({ lang: 'vi-VN' }));
    document.body.innerHTML = `<div class="ed">${f.html}</div>`;
    const bytes = await writeDocx({ ...f, html: document.querySelector('.ed')!.innerHTML });
    const g = await readDocx((bytes as Uint8Array).slice().buffer);
    expect(g.defaults.font).toBe('Times New Roman');
    expect(fontsOf(g.html, g.defaults.font)).toEqual(EXPECT_VI);
  });
  it('chủ đề tiếng Anh (en-US): phông Latin của chủ đề (Cambria / Calibri)', async () => {
    const f = await readDocx(await make({ lang: 'en-US' }));
    expect(f.defaults.font).toBe('Cambria');
    expect(fontsOf(f.html, f.defaults.font)).toEqual(['Cambria', 'Cambria', 'Cambria', 'Georgia', 'Georgia', 'Calibri', 'Courier New', 'Cambria', 'Calibri']);
  });
  it('tệp không ghi phông, cỡ chữ (không có chủ đề, không có mặc định): Times New Roman 10 như Word', async () => {
    const f = await readDocx(await make({ theme: false, defaults: false }));
    expect(f.defaults.font).toBe('Times New Roman');
    expect(f.defaults.size).toBe(10);
    expect(fontsOf(f.html, f.defaults.font).slice(0, 5)).toEqual(['Times New Roman', 'Times New Roman', 'Times New Roman', 'Georgia', 'Georgia']);
  });
});
