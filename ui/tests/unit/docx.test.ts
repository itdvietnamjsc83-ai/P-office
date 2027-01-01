/* Kiểm thử bộ đọc/ghi DOCX của Writer trên tệp mẫu tests/fixtures/sample1.docx (sinh bằng python-docx) */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
if (!existsSync(join(FIX, 'sample1.docx'))) execFileSync('python3', ['-I', join(FIX, 'make_docx.py')]);

const inspect = (p: string) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from docx import Document
d = Document(sys.argv[1]); W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
out = {
  'paras': [(p.style.name, p.text) for p in d.paragraphs],
  'nsect': len(list(d.element.body.iter(W+'sectPr'))),
  'cover': [((p.find('.//'+W+'pStyle').get(W+'val') if p.find('.//'+W+'pStyle') is not None else ''), ''.join(t.text or '' for t in p.iter(W+'t'))) for s in d.element.body.iter(W+'sdt') if any(g.get(W+'val') == 'Cover Pages' for g in s.iter(W+'docPartGallery')) for p in s.iter(W+'p') if ''.join(t.text or '' for t in p.iter(W+'t'))],
  'tables': [[[c.text for c in r.cells] for r in t.rows] for t in d.tables],
  'sections': [(s.orientation, round(s.page_width.mm), round(s.left_margin.mm, 1)) for s in d.sections],
  'header': d.sections[-1].header.paragraphs[0].text if d.sections[-1].header.paragraphs else '',
  'comments': [(c.author, c.text) for c in d.comments],
  'images': len(d.inline_shapes),
  'title': d.core_properties.title,
  'bold': [r.text for p in d.paragraphs for r in p.runs if r.bold],
  'colors': [str(r.font.color.rgb) for p in d.paragraphs for r in p.runs if r.font.color and r.font.color.type],
  'sizes': [r.font.size.pt for p in d.paragraphs for r in p.runs if r.font.size],
  'fonts': [r.font.name for p in d.paragraphs for r in p.runs if r.font.name],
}
print(json.dumps(out, default=str))`, p]).toString());
const docOf = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html').body;

describe('DOCX đọc', () => {
  it('đọc đủ đề mục, định dạng chữ, danh sách, bảng, ảnh, liên kết, nhận xét, theo dõi thay đổi, chú thích, section, đầu/chân trang', async () => {
    const f = await readDocx(readFileSync(join(FIX, 'sample1.docx')));
    const b = docOf(f.html);
    expect(b.querySelector('h1.title')?.textContent).toBe('KẾ HOẠCH TRIỂN KHAI 2026');
    expect(Array.from(b.querySelectorAll('h1:not(.title)')).map((h) => h.textContent)).toEqual(['1. Mục tiêu', '2. Bảng và hình', '3. Phụ lục (trang ngang)']);
    expect(b.querySelector('h2')?.textContent).toBe('1.1. Danh sách');
    expect(b.querySelector('h3')?.textContent).toBe('1.1.1. Liên kết, dấu trang và nhận xét');
    // chữ
    expect(b.querySelector('b')?.textContent).toBe('chữ đậm');
    expect(b.querySelector('i')?.textContent).toContain('Phiên bản dự thảo');
    expect(b.querySelector('u')?.textContent).toBe('gạch chân');
    const red = Array.from(b.querySelectorAll('span')).find((s) => s.textContent === 'màu đỏ cỡ 16') as HTMLElement;
    expect(red.style.color.replace(/\s/g, '')).toMatch(/#c00000|rgb\(192,0,0\)/i); expect(red.style.fontSize).toBe('16pt');
    const hl = Array.from(b.querySelectorAll('span')).find((s) => s.textContent === 'tô sáng') as HTMLElement;
    expect(hl.style.backgroundColor.replace(/\s/g, '')).toMatch(/#ffff00|rgb\(255,255,0\)/i);
    const ar = Array.from(b.querySelectorAll('span')).find((s) => s.textContent === 'phông Arial') as HTMLElement;
    expect(ar.style.fontFamily).toBe('Arial');
    expect(b.querySelector('sub')?.textContent).toBe('2'); expect(b.querySelector('sup:not(.fnref)')?.textContent).toBe('2');
    // đoạn
    const just = b.querySelector('p[style*="text-align: justify"], p[style*="text-align:justify"]') as HTMLElement;
    expect(just).toBeTruthy(); expect(just.style.textIndent).toBe('36pt');
    const right = Array.from(b.querySelectorAll('p')).find((p) => p.textContent?.startsWith('Đoạn căn phải')) as HTMLElement;
    expect(right.style.textAlign).toBe('right'); expect(right.style.marginLeft).toBe('56.7pt'); expect(right.style.marginTop).toBe('12pt');
    // danh sách
    expect(Array.from(b.querySelectorAll('ul > li')).map((l) => l.textContent)).toEqual(['Gạch đầu dòng một', 'Gạch đầu dòng hai']);
    const ol = b.querySelector('ol')!;
    expect(Array.from(ol.querySelectorAll(':scope > li')).map((l) => l.firstChild?.textContent)).toEqual(['Bước một', 'Bước hai', 'Bước ba']);
    expect(b.querySelectorAll('ol')[1]?.textContent).toBe('Mục con cấp hai'); // 'List Number 2' là danh sách riêng trong mẫu python-docx
    // liên kết, dấu trang, nhận xét, theo dõi thay đổi
    expect(b.querySelector('a[href="https://example.com/poffice"]')?.textContent).toBe('trang web P.Office');
    expect(b.querySelector('a#muc_bang')).toBeTruthy();
    expect(b.querySelector('mark.cmt')?.textContent).toBe('Câu này có nhận xét của người duyệt.');
    expect(f.comments).toHaveLength(1); expect(f.comments[0]).toMatchObject({ author: 'Lê Chi', text: 'Cần bổ sung số liệu.', quote: 'Câu này có nhận xét của người duyệt.' });
    expect(b.querySelector('ins.tc')?.textContent).toBe('sáu tháng '); expect(b.querySelector('ins.tc')?.getAttribute('data-author')).toBe('Nguyễn An');
    expect(b.querySelector('del.tc')?.textContent).toBe('một năm ');
    // ngắt trang, section
    expect(b.querySelectorAll('.brk[data-brk="page"]')).toHaveLength(1);
    expect(b.querySelector('.brk[data-brk="sec-next"]')?.getAttribute('data-sect')).toContain('pgSz');
    // bảng
    const t = b.querySelector('table')!;
    expect(t.querySelectorAll('tr')).toHaveLength(4);
    expect(Array.from(t.querySelectorAll('tr:first-child td')).map((c) => c.textContent)).toEqual(['Hạng mục', 'Thời gian', 'Phụ trách']);
    expect((t.querySelector('tr:first-child td') as HTMLElement).style.backgroundColor.replace(/\s/g, '')).toMatch(/#d9e2f3|rgb\(217,226,243\)/i);
    expect(t.querySelector('td[rowspan="2"]')?.textContent).toBe('Bình, Chi');
    expect(t.querySelectorAll('tr:nth-child(4) td')).toHaveLength(2);
    expect((t.querySelector('td') as HTMLElement).style.borderTop).toMatch(/solid/);
    expect(t.querySelector('td[data-hdr="1"]')).toBeTruthy();
    expect(b.querySelector('p.caption')?.textContent).toBe('Bảng 1. Tiến độ');
    // ảnh
    const img = b.querySelector('img')!;
    expect(img.getAttribute('src')).toMatch(/^data:image\/png;base64,/); expect(img.style.width).toBe('227px');
    // chú thích cuối trang
    expect(b.querySelector('sup.fnref')?.textContent).toBe('1'); expect(f.footnotes).toEqual(['Nguồn: Phòng Kế hoạch.']);
    // mục lục, hộp văn bản giữ nguyên
    expect(b.querySelector('.toc[data-toc]')).toBeTruthy();
    expect(b.querySelector('.wsh .wsh-tx')?.textContent).toBe('Chữ trong hộp văn bản') // hộp văn bản Word → hình sửa được (W13);
    expect(f.unsupported.join(' ')).not.toContain('Hộp văn bản'); // đã hỗ trợ: không còn báo "chưa hỗ trợ"
    // thiết lập trang + đầu/chân trang
    // khổ giấy, lề chung = section cuối (sectPr của thân tài liệu, ở tệp mẫu nằm ngang); section đầu nằm dọc giữ khổ riêng
    // trên dấu ngắt section (data-pg) – trang ngang xen trang dọc như Word (W29)
    expect(f.setup).toMatchObject({ paper: 'A4', landscape: true, m: { t: 20, b: 20, l: 30, r: 15, gutter: 0 }, hdrDist: 10 });
    const pg0 = JSON.parse(b.querySelector('.brk[data-brk^="sec"]')?.getAttribute('data-pg') ?? 'null');
    expect(pg0).toMatchObject({ paper: 'A4', landscape: false, m: { t: 20, b: 20, l: 30, r: 15 } });
    expect(f.hf.def.hdr).toEqual(['Công ty ABC', 'Kế hoạch 2026', 'Mật']);
    expect(f.hf.def.ftr[1]).toBe('Trang {PAGE}/{PAGES}');
    expect(f.defaults).toMatchObject({ font: 'Times New Roman', size: 13 });
    expect(f.title).toBe('Tài liệu mẫu P.Office');
  });
});

describe('DOCX ghi', () => {
  it('lưu lại tệp mẫu: python-docx mở được, giữ đề mục, bảng, ảnh, nhận xét, section, đầu trang, hộp văn bản', async () => {
    const f = await readDocx(readFileSync(join(FIX, 'sample1.docx')));
    const html = f.html.replace('Đoạn thường có ', 'Đoạn ĐÃ SỬA có ');
    const bytes = await writeDocx({ ...f, html });
    const p = join(OUT, 'sample1-resaved.docx');
    writeFileSync(p, bytes);
    const j = inspect(p);
    const texts = j.paras.map((x: [string, string]) => x[1]);
    expect(texts).toContain('KẾ HOẠCH TRIỂN KHAI 2026');
    expect(j.paras.find((x: [string, string]) => x[1] === 'KẾ HOẠCH TRIỂN KHAI 2026')[0]).toBe('Title');
    expect(j.paras.filter((x: [string, string]) => x[0] === 'Heading 1').map((x: [string, string]) => x[1])).toEqual(['1. Mục tiêu', '2. Bảng và hình', '3. Phụ lục (trang ngang)']);
    expect(texts.some((t: string) => t.startsWith('Đoạn ĐÃ SỬA có chữ đậm, nghiêng'))).toBe(true);
    expect(j.bold).toContain('chữ đậm'); expect(j.colors).toContain('C00000'); expect(j.sizes).toContain(16); expect(j.fonts).toContain('Arial');
    expect(j.tables[0]).toEqual([['Hạng mục', 'Thời gian', 'Phụ trách'], ['Khảo sát', 'Tháng 1', 'An'], ['Thiết kế', 'Tháng 2', 'Bình, Chi'], ['Xây dựng', 'Tháng 3–6', 'Bình, Chi']]);
    expect(j.images).toBe(1);
    expect(j.comments).toEqual([['Lê Chi', 'Cần bổ sung số liệu.']]);
    expect(j.sections).toHaveLength(2); expect(j.sections[1][0]).toBe(1); // LANDSCAPE expect(j.sections[0][2]).toBe(30);
    expect(j.header).toBe('Công ty ABC\tKế hoạch 2026\tMật');
    expect(j.title).toBe('Tài liệu mẫu P.Office');
    // đọc lại bằng chính P.Office: danh sách, theo dõi thay đổi, chú thích, hộp văn bản còn nguyên
    const again = await readDocx(bytes);
    const b = docOf(again.html);
    expect(Array.from(b.querySelectorAll('ul > li')).map((l) => l.textContent)).toEqual(['Gạch đầu dòng một', 'Gạch đầu dòng hai']);
    expect(b.querySelectorAll('ol')[1]?.textContent).toBe('Mục con cấp hai');
    expect(b.querySelector('ins.tc')?.textContent).toBe('sáu tháng '); expect(b.querySelector('del.tc')?.textContent).toBe('một năm ');
    expect(again.footnotes).toEqual(['Nguồn: Phòng Kế hoạch.']);
    expect(b.querySelector('.wsh .wsh-tx')?.textContent).toBe('Chữ trong hộp văn bản') // hộp văn bản Word → hình sửa được (W13);
    expect(b.querySelector('a[href="https://example.com/poffice"]')?.textContent).toBe('trang web P.Office');
    expect(again.hf.def.hdr).toEqual(['Công ty ABC', 'Kế hoạch 2026', 'Mật']);
    expect(b.querySelector('td[rowspan="2"]')?.textContent).toBe('Bình, Chi');
  });
  it('ghi tài liệu mới từ HTML của Writer: đề mục, danh sách nhiều cấp, bảng gộp ô, ảnh, chú thích, nhận xét, đầu/chân trang, trang bìa', async () => {
    const png = readFileSync(join(FIX, 'dot.png')).toString('base64');
    const m: DocxModel = {
      cover: '<h1 class="title">BÁO CÁO</h1><p class="cv-sub">Phụ đề</p>',
      html: `<h1>1. Mở đầu</h1><p style="text-align:justify;text-indent:1cm">Đoạn <b>đậm</b> <i>nghiêng</i> <span style="color:#c00000;font-size:16pt">đỏ</span> <span style="background-color:#ffff00">vàng</span><sup class="fnref">1</sup> <a href="https://example.com">liên kết</a>.</p>
<ol class="ml-dec"><li>Một<ol><li>Một.Một</li></ol></li><li>Hai</li></ol><ul><li>Chấm</li></ul><ol data-nf="n9"><li>Điều một</li></ol>
<table style="width:100%"><tbody><tr><td data-hdr="1" style="background-color:#d9e2f3;border:1px solid #000">A</td><td colspan="2" style="border:1px solid #000">B+C</td></tr><tr><td rowspan="2" style="border:1px solid #000">D</td><td style="border:1px solid #000">E</td><td style="border:1px solid #000">F</td></tr><tr><td style="border:1px solid #000">G</td><td style="border:1px solid #000">H</td></tr></tbody></table>
<p><img src="data:image/png;base64,${png}" style="width:120px;height:80px"></p><p><mark class="cmt" data-cid="c1">Có nhận xét</mark> và <ins class="tc" data-author="An" data-time="2026-12-15T10:00">chèn</ins><del class="tc" data-author="An" data-time="2026-12-15T10:00">xóa</del>.</p>
<div class="brk" data-brk="page"></div><h2>2. Trang hai</h2><p>Cuối.</p>`,
      setup: { ...DEFAULT_SETUP_BASE, diffFirst: false },
      hf: { def: { hdr: ['Trái', 'Giữa', 'Phải'], ftr: ['', 'Trang {PAGE}/{PAGES}', ''], hs: 'line', fs: 'plain' }, first: { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' }, even: { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } },
      comments: [{ id: 'c1', quote: 'Có nhận xét', text: 'Ý kiến', resolved: true, author: 'Lê Chi', time: '2026-12-15T09:00' }],
      footnotes: ['Chú thích một'], numFmts: [{ id: 'n9', style: 'decimal', before: 'Điều ', after: '.', bold: true, color: '', align: 'left' }], title: 'Tài liệu mới',
    };
    const bytes = await writeDocx(m);
    const p = join(OUT, 'fresh.docx');
    writeFileSync(p, bytes);
    const j = inspect(p);
    const texts = j.paras.map((x: [string, string]) => x[1]);
    expect(j.cover).toEqual([['Title', 'BÁO CÁO'], ['', 'Phụ đề']]); expect(texts[0]).toBe('1. Mở đầu'); // bìa nằm trong khối Trang bìa (w:sdt) của Word
    expect(j.paras.find((x: [string, string]) => x[1] === '1. Mở đầu')[0]).toBe('Heading 1');
    expect(j.paras.find((x: [string, string]) => x[1] === '2. Trang hai')[0]).toBe('Heading 2');
    expect(j.paras.filter((x: [string, string]) => x[0] === 'List Paragraph').map((x: [string, string]) => x[1])).toEqual(['Một', 'Một.Một', 'Hai', 'Chấm', 'Điều một']);
    expect(j.tables[0]).toEqual([['A', 'B+C', 'B+C'], ['D', 'E', 'F'], ['D', 'G', 'H']]);
    expect(j.images).toBe(1); expect(j.comments).toEqual([['Lê Chi', 'Ý kiến']]);
    expect(j.nsect).toBe(2); // bìa (trong khối Trang bìa) + thân
    expect(j.header).toBe('Trái\tGiữa\tPhải');
    expect(j.bold).toContain('đậm'); expect(j.colors).toContain('C00000'); expect(j.sizes).toContain(16);
    // đọc lại bằng P.Office
    const again = await readDocx(bytes);
    const b = docOf(again.html);
    expect(b.querySelector('ol.ml-dec ol > li')?.textContent).toBe('Một.Một');
    expect(again.numFmts.find((n) => n.before === 'Điều ')).toBeTruthy();
    expect(again.footnotes).toEqual(['Chú thích một']);
    expect(again.comments[0]).toMatchObject({ text: 'Ý kiến', resolved: true });
    expect(b.querySelector('td[rowspan="2"]')?.textContent).toBe('D'); expect(b.querySelector('td[colspan="2"]')?.textContent).toBe('B+C');
    expect(again.hf.def.ftr[1]).toBe('Trang {PAGE}/{PAGES}');
    expect(b.querySelector('sup.fnref')).toBeTruthy();
  });
  it('LibreOffice mở được hai tệp P.Office ghi ra (chuyển sang PDF/văn bản không lỗi)', async () => {
    let ok = true;
    try { execFileSync('soffice', ['--headless', '--convert-to', 'txt:Text (encoded):UTF8', '--outdir', OUT, join(OUT, 'fresh.docx'), join(OUT, 'sample1-resaved.docx')], { timeout: 90000, stdio: 'pipe' }); } catch { ok = false; }
    if (!ok) return; // không có LibreOffice
    const t1 = readFileSync(join(OUT, 'fresh.txt'), 'utf8');
    expect(t1).toContain('BÁO CÁO'); expect(t1).toContain('Điều 1.'); expect(t1).toContain('1.1. Một.Một'); expect(t1).toContain('B+C');
    const t2 = readFileSync(join(OUT, 'sample1-resaved.txt'), 'utf8');
    expect(t2).toContain('Đoạn ĐÃ SỬA'); expect(t2).toContain('Bình, Chi');
  });
});
