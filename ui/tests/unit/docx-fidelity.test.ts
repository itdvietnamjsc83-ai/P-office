/* Mở tệp Word giữ nguyên hiển thị (góp ý 1.0.2): số trang Word chèn trong điều khiển nội dung (sdt), kiểu đầu/chân trang */
import { describe, it, expect } from 'vitest';
import { mkdirSync, readFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readDocx } from '../../src/apps/writer/docx-read';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });

describe('Mở tệp Word giữ nguyên hiển thị', () => {
  it('số trang trong <w:sdt> (Chèn › Số trang của Word) ở chân trang và đầu trang', async () => {
    const f = join(OUT, 'so-trang-sdt.docx');
    execFileSync('python3', ['-I', '-c', `
import docx
from lxml import etree
d = docx.Document()
d.add_paragraph('Noi dung')
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def sdt(jc, extra=''):
    return etree.fromstring(f'''<w:sdt xmlns:w="{W}"><w:sdtPr><w:id w:val="1"/><w:docPartObj><w:docPartGallery w:val="Page Numbers (Bottom of Page)"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>
<w:p><w:pPr><w:pStyle w:val="Footer"/>{jc}</w:pPr>{extra}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE   \\\\* MERGEFORMAT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>''')
ft = d.sections[0].footer._element
for p in list(ft): ft.remove(p)
ft.append(sdt('<w:jc w:val="center"/>'))
ft.append(etree.fromstring(f'<w:p xmlns:w="{W}"/>'))
hd = d.sections[0].header._element
for p in list(hd): hd.remove(p)
hd.append(sdt('<w:jc w:val="right"/>', f'<w:r><w:t xml:space="preserve">Trang </w:t></w:r>'))
d.save(${JSON.stringify(f)})
`]);
    const r = await readDocx(new Uint8Array(readFileSync(f)).buffer);
    expect(r.hf.def.ftr[1]).toContain('{PAGE}');
    expect(r.hf.def.hdr[2]).toMatch(/Trang\s*\{PAGE\}/);
  });
});
