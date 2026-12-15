/* Đợt 4d: mẫu văn bản NĐ 30/2020 – mỗi mẫu ghi được DOCX hợp lệ, có Quốc hiệu, lề hành chính; LibreOffice mở được */
import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { TEMPLATES } from '../../src/apps/writer/templates';
import { writeDocx } from '../../src/apps/writer/docx-write';
import { DEFAULT_SETUP_BASE, MARGIN_PRESETS } from '../../src/apps/writer/layout';
import type { HFAll } from '../../src/apps/writer/docx-common';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const PY = `
import sys, json
from docx import Document
d = Document(sys.argv[1]); s = d.sections[0]
txt = '\\n'.join(p.text for p in d.paragraphs)
for t in d.tables:
    for r in t.rows:
        for c in r.cells: txt += '\\n' + c.text
print(json.dumps({'text': txt, 'top': s.top_margin.mm, 'left': s.left_margin.mm, 'right': s.right_margin.mm, 'tables': len(d.tables)}))`;
const hf: HFAll = { def: { hdr: ['', '{PAGE}', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' }, first: { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' }, even: { hdr: ['', '{PAGE}', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } };

describe('mẫu NĐ 30/2020', () => {
  it('có đủ 8 mẫu, id duy nhất, nội dung có Quốc hiệu – Tiêu ngữ và khối ký', () => {
    expect(TEMPLATES.length).toBe(8);
    expect(new Set(TEMPLATES.map((t) => t.id)).size).toBe(8);
    for (const t of TEMPLATES) { expect(t.html).toContain('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'); expect(t.html).toContain('Độc lập - Tự do - Hạnh phúc'); }
    expect(TEMPLATES.filter((t) => t.id !== 'bien-ban').every((t) => t.html.includes('Nơi nhận'))).toBe(true);
  });
  it('ghi DOCX: python-docx đọc đủ chữ, lề 20/30/15 mm; LibreOffice chuyển PDF được (công văn, quyết định)', async () => {
    for (const t of TEMPLATES) {
      const bytes = await writeDocx({ html: t.html, setup: { ...DEFAULT_SETUP_BASE, m: { ...MARGIN_PRESETS[0].m } }, hf, comments: [], footnotes: [], numFmts: [], track: false, title: t.name });
      const p = join(OUT, 'tpl-' + t.id + '.docx'); writeFileSync(p, bytes);
      const r = JSON.parse(execFileSync('python3', ['-I', '-c', PY, p]).toString());
      expect(r.text).toContain('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM');
      if (t.id !== 'cong-van') expect(r.text).toContain(t.name.toUpperCase().slice(0, 6));
      expect(Math.round(r.top)).toBe(20); expect(Math.round(r.left)).toBe(30); expect(Math.round(r.right)).toBe(15);
      expect(r.tables).toBeGreaterThanOrEqual(1);
      if (t.id === 'cong-van' || t.id === 'quyet-dinh') {
        execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, p], { stdio: 'ignore', timeout: 90000 });
        const txt = execFileSync('pdftotext', ['-layout', p.replace(/\.docx$/, '.pdf'), '-']).toString();
        expect(txt).toContain('Độc lập - Tự do - Hạnh phúc');
        expect(txt).toMatch(/GIÁM ĐỐC/);
      }
    }
  });
});
