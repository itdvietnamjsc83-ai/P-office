/* Mở tài liệu Word 97–2003 (.doc): chuyển sang DOCX rồi đọc như tệp .docx (góp ý 18/12/2026). */
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { docToDocx } from '../../src/apps/writer/doc-read';
import { readDocx } from '../../src/apps/writer/docx-read';
import { isCfb } from '../../src/apps/ooxml/cfb';

const load = async () => {
  const b = readFileSync(join(__dirname, '../fixtures/legacy/sample.doc'));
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
});
