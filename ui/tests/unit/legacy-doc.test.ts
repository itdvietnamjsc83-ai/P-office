/* Mở tài liệu Word 97–2003 (.doc): chuyển sang DOCX rồi đọc như tệp .docx (góp ý 18/12/2026). */
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { docToDocx } from '../../src/apps/writer/doc-read';
import { readDocx } from '../../src/apps/writer/docx-read';
import { isCfb } from '../../src/apps/ooxml/cfb';

const load = async (name = 'sample') => {
  const b = readFileSync(join(__dirname, `../fixtures/legacy/${name}.doc`));
  const ab = b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  expect(isCfb(new Uint8Array(ab, 0, 8))).toBe(true);
  const r = await docToDocx(ab);
  return { r, f: await readDocx(r.docx) };
};

describe('Mở tài liệu Word 97–2003 (.doc)', () => {
  it('đọc đề mục, chữ đậm màu, danh sách số, bảng, ảnh, chân trang, trang ngang', async () => {
    const { f } = await load();
    const h = f.html;
    expect(h).toMatch(/<h1[^>]*>.*THUYẾT MINH DỰ ÁN/);
    expect(h).toMatch(/<h2[^>]*>.*Mục tiêu/);
    expect(h).toMatch(/<b><span style="color:#C00000">chữ đậm màu đỏ<\/span><\/b>/);
    expect((h.match(/<ol[^>]*>(.*?)<\/ol>/)?.[1].match(/<li/g) ?? []).length).toBe(3);
    expect(h).toMatch(/<table[\s\S]*border-top:0.5pt solid #000000[\s\S]*Máy chủ[\s\S]*<\/table>/);
    expect(h).toMatch(/<img[^>]+src="data:image\/png/);
    expect(JSON.stringify(f.hf)).toContain('Chân trang thử');
    expect(f.setup.landscape).toBe(true); // section cuối là trang ngang
    expect(h).toMatch(/data-sect="[^"]*w:pgSz/); // section đầu (trang dọc) giữ riêng
  });
  it('đánh dấu là tệp cũ: ghi lại thành .docx đọc được', async () => {
    const { r } = await load();
    const JSZip = (await import('jszip')).default;
    const z = await JSZip.loadAsync(r.docx);
    expect(Object.keys(z.files)).toEqual(expect.arrayContaining(['word/document.xml', 'word/styles.xml', 'word/numbering.xml', '[Content_Types].xml']));
  });
  it('W161: hợp đồng – tắt khoảng cách Tự động, tắt nghiêng của kiểu, viền trang, số trang từ 0, hình VML, hộp chữ, ảnh đầu trang, lề ô', async () => {
    const { r } = await load('contract');
    const JSZip = (await import('jszip')).default;
    const z = await JSZip.loadAsync(r.docx), x = await z.file('word/document.xml')!.async('string');
    const para = (s: string) => { const i = x.indexOf(s); return x.slice(x.lastIndexOf('<w:p>', i), i); };
    expect(para('Căn cứ số 1.')).toMatch(/<w:i w:val="0"\/>/); expect(para('Căn cứ số 2.')).not.toMatch(/<w:i[ /]/);
    expect(para('Căn cứ số 2.')).toMatch(/<w:spacing[^>]*w:before="0"[^>]*w:after="0"/);
    expect(para('Khoản 8.')).toMatch(/w:fill="FFE699"[\s\S]*w:line="360" w:lineRule="exact"/);
    expect(x).toMatch(/<w:pgBorders[^>]*><w:top w:val="double" w:sz="6"/); expect(x).toMatch(/<w:pgNumType[^>]*w:start="0"/);
    expect(x).toMatch(/<v:line [^>]*from="150pt,6pt" to="310pt,6pt"/); expect(x).toMatch(/<v:rect [^>]*width:90pt;height:40pt[^>]*fillcolor="#FFFF99" strokecolor="#C00000"/);
    expect(x).toMatch(/<v:group [\s\S]*<v:oval [\s\S]*<\/v:group>/); expect(x).toMatch(/<w:txbxContent>[\s\S]*Chữ trong hộp[\s\S]*<\/w:txbxContent>/);
    const hd = Object.keys(z.files).filter((n) => /^word\/header\d+\.xml$/.test(n)), rel = hd.map((n) => z.file(n.replace('word/', 'word/_rels/') + '.rels')).filter(Boolean);
    expect(rel.length).toBeGreaterThan(0); expect(await rel[0]!.async('string')).toMatch(/media\/image\d+\.png/);
    // mỗi numId trong tài liệu đều có định nghĩa
    const nx = await z.file('word/numbering.xml')!.async('string'); for (const m of x.matchAll(/<w:numId w:val="(\d+)"/g)) if (m[1] !== '0') expect(nx).toContain(`<w:num w:numId="${m[1]}"`);
  });
});
