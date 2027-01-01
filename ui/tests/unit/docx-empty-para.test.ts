/* Góp ý 17/12/2026: bảng ký tên (ĐẠI DIỆN BÊN A/B, GIÁM ĐỐC, các dòng trống, họ tên) lưu bằng P.Office rồi mở lại trên Word
   thì khoảng trống dài gần gấp đôi. Nguyên nhân: <br> giữ chỗ của đoạn trống bị ghi thành w:br (Word hiện thêm một dòng).
   Đoạn trống phải ghi thành đoạn trống; định dạng dấu đoạn (w:pPr/w:rPr – cỡ chữ quyết định chiều cao dòng trống) giữ nguyên. */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx, trailingBr } from '../../src/apps/writer/docx-write';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const yOf = (pdf: string, word: string) => {
  const m = execFileSync('pdftotext', ['-bbox', pdf, '-']).toString().match(new RegExp(`yMin="([\\d.]+)"[^>]*>${word}<`));
  return m ? +m[1] : NaN;
};

describe('Đoạn trống và dấu đoạn khi lưu DOCX', () => {
  it('bảng ký tên: không ghi w:br cho đoạn trống, giữ cỡ chữ dấu đoạn; LibreOffice dựng cùng khoảng cách như tệp gốc', async () => {
    const src = join(OUT, 'ky-ten.docx');
    execFileSync('python3', ['-I', join(__dirname, '..', 'fixtures', 'make_sig_table.py'), src]);
    const f = await readDocx(new Uint8Array(readFileSync(src)).buffer);
    expect(f.html).toContain('font-size:14pt'); // đoạn trống lấy cỡ của dấu đoạn (Normal 12pt, dấu đoạn 14pt)
    const div = document.createElement('div'); div.innerHTML = f.html; document.body.appendChild(div);
    const bytes = await writeDocx({ ...f, html: div.innerHTML });
    const out = join(OUT, 'ky-ten-luu-lai.docx'); writeFileSync(out, bytes);
    const x = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
    expect(x).not.toContain('<w:br/>');
    expect(x.match(/<w:p><w:pPr><w:jc w:val="center"\/><w:rPr><w:b\/><w:sz w:val="28"\/><\/w:rPr><\/w:pPr><\/w:p>/g)?.length).toBe(8);
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, src, out], { stdio: 'ignore', timeout: 120000 });
    const gap = (pdf: string) => yOf(pdf, 'Giang') - yOf(pdf, 'GIÁM');
    expect(Math.abs(gap(join(OUT, 'ky-ten-luu-lai.pdf')) - gap(join(OUT, 'ky-ten.pdf')))).toBeLessThan(1);
  });

  it('chỉ bỏ <br> giữ chỗ ở cuối đoạn; <br> giữa đoạn và dòng trống cuối (hai <br>) vẫn giữ', () => {
    const nodes = (h: string) => { const p = document.createElement('p'); p.innerHTML = h; return { p, n: Array.from(p.childNodes) }; };
    let t = nodes('<br>'); expect(trailingBr(t.n)).toBe(t.p.firstChild);
    t = nodes('abc<b>def<br></b>'); expect(trailingBr(t.n)).toBe(t.p.querySelector('br'));
    t = nodes('abc<br>def'); expect(trailingBr(t.n)).toBeNull();
    t = nodes('abc<br><br>'); expect(trailingBr(t.n)).toBe(t.p.lastChild); // chỉ bỏ cái cuối: dòng trống thứ hai vẫn còn
    t = nodes('<span class="tabst">\u00a0</span><br>'); expect(trailingBr(t.n)).toBe(t.p.lastChild);
    t = nodes('<img src="x.png"><br>'); expect(trailingBr(t.n)).toBe(t.p.lastChild);
  });
});
