/* 24/12/2026 (W98, W100): w:kern bật giãn cặp chữ như Word; dấu ngắt trang cuối đoạn; loại section đọc và ghi đúng chỗ */
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const make = async (body: string, o: { kern?: boolean; compat?: string } = {}) => {
  const z = new JSZip(), rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  z.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${ct}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${ct}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${ct}.settings+xml"/></Types>`);
  z.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`);
  z.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${rel}/settings" Target="settings.xml"/></Relationships>`);
  z.file('word/styles.xml', `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>${o.kern ? '<w:kern w:val="2"/>' : ''}<w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`);
  z.file('word/settings.xml', `<w:settings ${NS}><w:compat>${o.compat ?? ''}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat></w:settings>`);
  z.file('word/document.xml', `<w:document ${NS}><w:body>${body}</w:body></w:document>`);
  return z.generateAsync({ type: 'arraybuffer' });
};
const P = (t: string, r = '', x = '') => `<w:p><w:r>${r ? `<w:rPr>${r}</w:rPr>` : ''}<w:t>${t}</w:t>${x}</w:r></w:p>`;
const SZ = '<w:pgSz w:w="11906" w:h="16838"/>', LS = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>';
const S = (type: string, x = '', sz = SZ) => `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}${sz}<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>${x || '<w:cols w:space="720"/>'}</w:sectPr>`;
const SP = (type: string, x = '', sz = SZ) => `<w:p><w:pPr>${S(type, x, sz)}</w:pPr></w:p>`;
const docOf = async (b: Uint8Array | ArrayBuffer) => (await JSZip.loadAsync(b)).file('word/document.xml')!.async('string');

describe('Giãn cặp chữ (w:kern)', () => {
  it('mặc định của tệp bật kerning; chữ riêng tắt bằng w:kern = 0', async () => {
    const f = await readDocx(await make(P('Một') + P('Hai', '<w:kern w:val="0"/>'), { kern: true }));
    expect(f.defaults?.kern).toBe(true);
    expect(f.html).toMatch(/font-kerning:\s*none[^>]*>Hai/); expect(f.html).not.toMatch(/font-kerning[^>]*>Một/);
  });
  it('tệp không ghi w:kern thì không bật; ngưỡng tính theo nửa điểm', async () => {
    const f = await readDocx(await make(P('Một') + P('Hai', '<w:kern w:val="28"/>') + P('Ba', '<w:kern w:val="28"/><w:sz w:val="32"/>')));
    expect(f.defaults?.kern).toBeFalsy(); expect(f.html).not.toMatch(/font-kerning[^>]*>Hai/); expect(f.html).toMatch(/font-kerning:\s*normal[^>]*>Ba/);
  });
});
describe('Dấu ngắt trang ở cuối đoạn', () => {
  const body = P('Trước', '', '<w:br w:type="page"/>') + P('Sau');
  const between = (h: string) => /data-brk="page"[\s\S]*?<\/div>([\s\S]*?)<p[^>]*>Sau/.exec(h)?.[1];
  it('dấu đoạn ở lại trang cũ; tệp cũ có splitPgBreakAndParaMark thì sang trang mới', async () => {
    expect(between((await readDocx(await make(body))).html)).toBe('');
    expect(between((await readDocx(await make(body, { compat: '<w:splitPgBreakAndParaMark/>' }))).html)).toMatch(/<p/);
  });
});
describe('Loại section và số cột', () => {
  const body = P('A') + SP('') + P('B') + SP('continuous', '<w:cols w:num="2" w:sep="1" w:space="567"/>') + P('C') + SP('continuous') + P('D') + S('continuous', '', LS);
  it('dấu ngắt lấy loại của section đứng sau; khác khổ giấy thì sang trang mới; lưu lại không đổi tệp', async () => {
    const f = await readDocx(await make(body));
    expect([...f.html.matchAll(/data-brk="([\w-]+)"/g)].map((m) => m[1])).toEqual(['sec-cont', 'sec-cont', 'sec-next']);
    expect(f.html).toMatch(/<div class="cols" style="column-count:2;column-gap:28.35pt;column-rule[^>]*><p[^>]*>B/);
    const x = await docOf(await writeDocx(f));
    expect([...x.matchAll(/<w:type w:val="(\w+)"/g)].map((m) => m[1])).toEqual(['continuous', 'continuous', 'continuous']);
    expect([...x.matchAll(/<w:cols [^>]*>/g)].map((m) => /w:num="(\d)"/.exec(m[0])?.[1] ?? '1')).toEqual(['1', '2', '1', '1']);
  });
  it('bỏ khung cột hoặc đổi loại ngắt: chỉ sectPr liên quan đổi', async () => {
    const f = await readDocx(await make(body));
    const html = f.html.replace(/<div class="cols"[^>]*>([\s\S]*?)<\/div>/, '$1').replace('data-brk="sec-cont"', 'data-brk="sec-next"');
    const x = await docOf(await writeDocx({ ...f, html }));
    expect([...x.matchAll(/<w:type w:val="(\w+)"/g)].map((m) => m[1])).toEqual(['continuous', 'continuous']);
    expect(x).not.toContain('w:num="2"');
  });
});
