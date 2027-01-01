/* Đợt 4b: dấu trang, tham chiếu chéo, danh mục bảng/hình, ảnh bao quanh văn bản – ghi DOCX và đọc lại */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const docOf = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html').body;
const hf = { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } as const;

describe('DOCX – dấu trang, tham chiếu chéo, danh mục, bao quanh', () => {
  it('ghi bookmark, trường REF/PAGEREF, trường TOC \\c, ảnh neo float; Word/LibreOffice/P.Office đọc lại đúng', async () => {
    const png = readFileSync(join(FIX, 'dot.png')).toString('base64');
    const m: DocxModel = {
      html: `<div class="toc tof" contenteditable="false" data-toc="1" data-tof="Bảng" data-instr='TOC \\h \\z \\c "Bảng"'><div class="toc-row" data-l="1"><span class="toc-t">Bảng 1. Nhân sự</span><span class="toc-p">1</span></div></div>
<h1 id="muc1">1. Mở đầu</h1><p><a id="dau_trang_a" class="bm"></a>Đoạn có dấu trang. Xem <a href="#muc1" class="xref" data-xref="text">1. Mở đầu</a> và <a href="#dau_trang_a" class="xref" data-xref="page">trang 1</a>.</p>
<p class="caption" id="cap1">Bảng 1. Nhân sự</p><table><tbody><tr><td>A</td><td>B</td></tr></tbody></table>
<p><img src="data:image/png;base64,${png}" style="width:60px;height:40px;float:right;margin:4px 0 4px 12px">Chữ bao quanh bên trái ảnh.</p>`,
      setup: { ...DEFAULT_SETUP_BASE, diffFirst: false },
      hf: { def: hf, first: hf, even: hf } as DocxModel['hf'],
      comments: [], footnotes: [], title: 'Tham chiếu',
    };
    const bytes = await writeDocx(m);
    const p = join(OUT, 'refs.docx');
    writeFileSync(p, bytes);
    const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile, re
z = zipfile.ZipFile(sys.argv[1]); x = z.read('word/document.xml').decode()
print(json.dumps({
  'bookmarks': re.findall(r'w:bookmarkStart[^>]*w:name="([^"]+)"', x),
  'refs': [t.strip() for t in re.findall(r'<w:instrText[^>]*>([^<]*REF [^<]*)</w:instrText>', x)],
  'toc_instr': re.findall(r'<w:instrText[^>]*>([^<]*TOC[^<]*)</w:instrText>', x),
  'float': 'wp:anchor' in x, 'wrap': bool(re.search(r'<wp:wrapSquare', x)),
  'caption': 'w:val="Caption"' in x,
}))`, p]).toString());
    expect(j.bookmarks).toEqual(expect.arrayContaining(['muc1', 'dau_trang_a', 'cap1']));
    expect(j.refs).toEqual(['REF muc1 \\h', 'PAGEREF dau_trang_a \\h']); // tham chiếu chéo ghi thành trường để Word cập nhật được
    expect(j.toc_instr[0].replace(/&quot;/g, '"')).toMatch(/TOC \\h \\z \\c "Bảng"/);
    expect(j.float).toBe(true); expect(j.wrap).toBe(true); expect(j.caption).toBe(true);
    // python-docx mở được
    execFileSync('python3', ['-I', '-c', 'import sys; from docx import Document; Document(sys.argv[1])', p]);
    // đọc lại bằng P.Office
    const f = await readDocx(bytes);
    const b = docOf(f.html);
    expect(b.querySelector('.toc.tof')?.getAttribute('data-tof')).toBe('Bảng');
    expect(Array.from(b.querySelectorAll('a.bm')).map((a) => a.id)).toEqual(expect.arrayContaining(['dau_trang_a']));
    expect(Array.from(b.querySelectorAll('a[href^="#"]')).map((a) => a.getAttribute('href'))).toEqual(expect.arrayContaining(['#muc1', '#dau_trang_a']));
    expect(b.querySelector('p.caption')?.textContent).toBe('Bảng 1. Nhân sự');
    const img = b.querySelector('img') as HTMLImageElement;
    expect(img.style.float).toBe('right');
  });
  it('LibreOffice chuyển refs.docx sang PDF không lỗi, văn bản có đủ dấu trang/danh mục', () => {
    const p = join(OUT, 'refs.docx');
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, p], { stdio: 'ignore', timeout: 120000 });
    const txt = execFileSync('pdftotext', [join(OUT, 'refs.pdf'), '-']).toString();
    expect(txt).toContain('Mở đầu');
    expect(txt).toContain('Bảng 1. Nhân sự');
    expect(txt).toContain('Chữ bao quanh');
  });
});
