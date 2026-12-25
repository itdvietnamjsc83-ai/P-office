/* L8: Trích dẫn và Tài liệu tham khảo – định dạng theo kiểu, b:Sources (customXml) ghi/đọc, trường CITATION/BIBLIOGRAPHY trong DOCX */
import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync, rmSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import JSZip from 'jszip';
import { bibEntries, biblioHtml, citeInstr, citeOrder, citeText, entryHtml, makeTag, parseAuthors, parseCite, readSources, sourcesXml, type BibSource } from '../../src/apps/writer/biblio';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const docOf = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html').body;
const hf = { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } as const;
const book: BibSource = { tag: 'Ngu20', type: 'Book', authors: parseAuthors('Nguyễn, Văn An; Trần, Thị Bình'), title: 'Kinh tế số Việt Nam', year: '2020', city: 'Hà Nội', publisher: 'NXB Chính trị quốc gia' };
const art: BibSource = { tag: 'Le21', type: 'JournalArticle', authors: parseAuthors('Lê, Minh'), title: 'Chuyển đổi số trong cơ quan nhà nước', journal: 'Tạp chí Quản lý nhà nước', year: '2021', volume: '5', issue: '2', pages: '10-25' };
const web: BibSource = { tag: 'Bo22', type: 'InternetSite', authors: [], corporate: 'Bộ Thông tin và Truyền thông', title: 'Chương trình chuyển đổi số quốc gia', site: 'mic.gov.vn', year: '2022', url: 'https://mic.gov.vn/cds', dayAcc: '1', monthAcc: '12', yearAcc: '2026' };
const map = new Map([book, art, web].map((s) => [s.tag, s]));

describe('Trích dẫn – định dạng theo kiểu', () => {
  it('thẻ nguồn như Word, tác giả "Họ, Tên"', () => {
    expect(makeTag(book, new Set())).toBe('Ngu20');
    expect(makeTag(book, new Set(['Ngu20']))).toBe('Ngu202');
    expect(makeTag({ authors: parseAuthors('Đỗ, Hùng'), year: '2019' }, new Set())).toBe('Do19');
    expect(parseAuthors('Nguyễn Văn An')).toEqual([{ last: 'Nguyễn Văn An', first: '' }]);
  });
  it('trích dẫn trong bài: APA, Chicago, MLA, IEEE, ISO 690 số; trang, bỏ tác giả', () => {
    const ord = citeOrder(['Le21', 'Ngu20'], [book, art, web]);
    expect(citeText({ tags: ['Ngu20'] }, map, 'APA', ord)).toBe('(Nguyễn & Trần, 2020)');
    expect(citeText({ tags: ['Ngu20'], pages: '12' }, map, 'APA', ord)).toBe('(Nguyễn & Trần, 2020, tr. 12)');
    expect(citeText({ tags: ['Ngu20', 'Le21'] }, map, 'APA', ord)).toBe('(Nguyễn & Trần, 2020; Lê, 2021)');
    expect(citeText({ tags: ['Le21'], noAuthor: true }, map, 'APA', ord)).toBe('(2021)');
    expect(citeText({ tags: ['Le21'], pages: '12' }, map, 'Chicago', ord)).toBe('(Lê 2021, 12)');
    expect(citeText({ tags: ['Le21'], pages: '12' }, map, 'MLA', ord)).toBe('(Lê 12)');
    expect(citeText({ tags: ['Ngu20'] }, map, 'IEEE', ord)).toBe('[2]');
    expect(citeText({ tags: ['Le21'] }, map, 'ISO690Nmerical', ord)).toBe('(1)');
    expect(citeText({ tags: ['ChoGiuCho1'] }, new Map([['ChoGiuCho1', { tag: 'ChoGiuCho1', type: 'Misc', authors: [], title: '' } as BibSource]]), 'APA', ord)).toBe('(ChoGiuCho1)');
  });
  it('mục tài liệu: APA nghiêng tên sách/tạp chí, IEEE đánh số theo thứ tự trích dẫn, xếp ABC theo tác giả', () => {
    expect(entryHtml(book, 'APA')).toBe('Nguyễn, V. A., &amp; Trần, T. B. (2020). <i>Kinh tế số Việt Nam</i>. Hà Nội: NXB Chính trị quốc gia.');
    expect(entryHtml(art, 'APA')).toBe('Lê, M. (2021). Chuyển đổi số trong cơ quan nhà nước. <i>Tạp chí Quản lý nhà nước</i>, <i>5</i>(2), 10-25.');
    expect(entryHtml(web, 'APA')).toContain('Truy xuất ngày 1/12/2026 từ https://mic.gov.vn/cds');
    expect(entryHtml(art, 'IEEE', 1)).toBe('[1] M. Lê, "Chuyển đổi số trong cơ quan nhà nước," <i>Tạp chí Quản lý nhà nước</i>, vol. 5, no. 2, tr. 10-25, 2021.');
    const ord = citeOrder(['Le21', 'Ngu20'], [book, art, web]);
    expect(bibEntries([book, art, web], 'IEEE', ord).map((e) => e.slice(0, 4))).toEqual(['[1] ', '[2] ', '[3] ']);
    expect(bibEntries([book, art, web], 'APA', ord).map((e) => e.slice(0, 3))).toEqual(['Bộ ', 'Lê,', 'Ngu']);
    expect(biblioHtml('Tài liệu tham khảo', ['x'], 'APA')).toBe('<p class="biblio-h">Tài liệu tham khảo</p><p class="biblio-e">x</p>');
  });
  it('mã trường CITATION ↔ tham số', () => {
    const i = citeInstr({ tags: ['Ngu20', 'Le21'], pages: '12', noYear: true });
    expect(i).toBe('CITATION Ngu20 \\l 1066 \\p 12 \\y \\m Le21');
    expect(parseCite(i)).toEqual({ tags: ['Ngu20', 'Le21'], pages: '12', noYear: true });
  });
  it('b:Sources như Word: ghi → đọc lại đủ trường; trường lạ (ISBN), vai trò khác (Biên tập), kiểu nguồn lạ được giữ', () => {
    const x = sourcesXml([book, art, web], 'IEEE');
    expect(x).toContain('SelectedStyle="\\IEEE2006OfficeOnline.xsl"');
    expect(x).toContain('<b:Corporate>Bộ Thông tin và Truyền thông</b:Corporate>');
    const r = readSources(x)!;
    expect(r.style).toBe('IEEE');
    expect(r.sources.map((s) => s.tag)).toEqual(['Ngu20', 'Le21', 'Bo22']);
    expect(r.sources[0].authors).toEqual(book.authors);
    expect(r.sources[1]).toMatchObject({ journal: art.journal, volume: '5', issue: '2', pages: '10-25' });
    expect(r.sources[2]).toMatchObject({ corporate: web.corporate, url: web.url, dayAcc: '1' });
    const word = `<?xml version="1.0"?><b:Sources SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6" xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"><b:Source><b:Tag>Pat08</b:Tag><b:SourceType>Patent</b:SourceType><b:Guid>{1}</b:Guid><b:Author><b:Author><b:NameList><b:Person><b:Last>Phạm</b:Last><b:First>Hà</b:First></b:Person></b:NameList></b:Author><b:Editor><b:NameList><b:Person><b:Last>Vũ</b:Last></b:Person></b:NameList></b:Editor></b:Author><b:Title>Sáng chế</b:Title><b:Year>2008</b:Year><b:StandardNumber>ISBN 978</b:StandardNumber><b:RefOrder>1</b:RefOrder></b:Source></b:Sources>`;
    const w = readSources(word)!;
    expect(w.sources[0]).toMatchObject({ type: 'Misc', origType: 'Patent', title: 'Sáng chế', authors: [{ last: 'Phạm', first: 'Hà' }] });
    const back = sourcesXml(w.sources, w.style);
    expect(back).toContain('<b:SourceType>Patent</b:SourceType>');
    expect(back).toMatch(/<b:Editor>.*Vũ.*<\/b:Editor>/);
    expect(back).toMatch(/<b:StandardNumber>ISBN 978<\/b:StandardNumber>/);
  });
});

describe('Trích dẫn – DOCX', () => {
  const model = (html: string): DocxModel => ({ html, setup: { ...DEFAULT_SETUP_BASE, diffFirst: false }, hf: { def: hf, first: hf, even: hf } as DocxModel['hf'], comments: [], footnotes: [], title: 'Trích dẫn', sources: [book, art], bibStyle: 'APA' });
  const html = `<p>Kinh tế số <span class="fld cite" contenteditable="false" data-instr="CITATION Ngu20 \\l 1066">(Nguyễn &amp; Trần, 2020)</span> và chuyển đổi số <span class="fld cite" contenteditable="false" data-instr="CITATION Le21 \\l 1066 \\p 12">(Lê, 2021, tr. 12)</span>.</p>
<div class="biblio" contenteditable="false" data-biblio="Tài liệu tham khảo">${biblioHtml('Tài liệu tham khảo', bibEntries([book, art], 'APA', new Map()), 'APA')}</div>`;
  it('ghi sdt w:citation + CITATION, khối Bibliographies + BIBLIOGRAPHY, customXml b:Sources; đọc lại đủ', async () => {
    const bytes = await writeDocx(model(html));
    const p = join(OUT, 'cite.docx'); writeFileSync(p, bytes);
    const z = await JSZip.loadAsync(bytes);
    const x = await z.file('word/document.xml')!.async('string');
    expect((x.match(/<w:citation\/>/g) ?? []).length).toBe(2);
    expect(x).toContain('w:instr=" CITATION Le21 \\l 1066 \\p 12 "');
    expect(x).toContain('<w:docPartGallery w:val="Bibliographies"/>');
    expect(x).toContain(' BIBLIOGRAPHY ');
    const items = Object.keys(z.files).filter((f) => /^customXml\/item\d+\.xml$/.test(f));
    expect(items.length).toBe(1);
    expect(await z.file(items[0])!.async('string')).toContain('<b:Tag>Ngu20</b:Tag>');
    expect(await z.file('[Content_Types].xml')!.async('string')).toContain('customXmlProperties+xml');
    expect(await z.file('word/_rels/document.xml.rels')!.async('string')).toContain('relationships/customXml"');
    execFileSync('python3', ['-I', '-c', 'import sys; from docx import Document; Document(sys.argv[1])', p]);
    const f = await readDocx(bytes);
    expect(f.sources?.map((s) => s.tag)).toEqual(['Ngu20', 'Le21']);
    expect(f.bibStyle).toBe('APA');
    expect(f.bibPart).toBe(items[0]);
    const b = docOf(f.html);
    const cites = Array.from(b.querySelectorAll<HTMLElement>('.fld.cite'));
    expect(cites.map((c) => c.textContent)).toEqual(['(Nguyễn & Trần, 2020)', '(Lê, 2021, tr. 12)']);
    expect(parseCite(cites[1].dataset.instr!).pages).toBe('12');
    const bl = b.querySelector<HTMLElement>('.biblio')!;
    expect(bl.dataset.biblio).toBe('Tài liệu tham khảo');
    expect(Array.from(bl.querySelectorAll('.biblio-e')).map((e) => e.textContent?.slice(0, 3))).toEqual(['Lê,', 'Ngu']);
    expect(f.unsupported.join(' ')).not.toMatch(/Điều khiển nội dung/);
    // lưu lại không đổi: khối danh mục gốc giữ nguyên, nguồn ghi vào đúng phần customXml cũ
    const again = await writeDocx({ ...f, html: b.innerHTML });
    const z2 = await JSZip.loadAsync(again);
    expect(Object.keys(z2.files).filter((k) => /^customXml\/item\d+\.xml$/.test(k))).toEqual(items);
    expect((await z2.file('word/document.xml')!.async('string')).match(/Bibliographies/g)?.length).toBe(1);
  });
  it('LibreOffice mở được và hiện chữ trích dẫn + danh mục', () => {
    const p = join(OUT, 'cite.docx');
    rmSync(join(OUT, 'cite.pdf'), { force: true });
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, p], { stdio: 'ignore', timeout: 120000 });
    const txt = execFileSync('pdftotext', [join(OUT, 'cite.pdf'), '-']).toString();
    expect(txt).toContain('(Nguyễn & Trần, 2020)');
    expect(txt).toContain('Tài liệu tham khảo');
    expect(txt).toContain('Kinh tế số Việt Nam');
  });
});
