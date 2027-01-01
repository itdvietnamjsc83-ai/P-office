/* Đợt 4d: biểu đồ P.Office trong Writer → phần chart của DOCX (Word/python-docx đọc được), đọc lại thành biểu đồ sửa được; không sửa → giữ XML gốc */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { chartHtml, decodeSpec, DEFAULT_CHART } from '../../src/apps/writer/chart';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const PY = `
import sys, json, zipfile, re
z = zipfile.ZipFile(sys.argv[1])
names = z.namelist()
charts = sorted(n for n in names if n.startswith('word/charts/') and n.endswith('.xml') and '_rels' not in n)
doc = z.read('word/document.xml').decode()
ct = z.read('[Content_Types].xml').decode()
rels = z.read('word/_rels/document.xml.rels').decode()
out = {'charts': charts, 'nchart_in_doc': doc.count('drawingml/2006/chart'), 'ct_ok': 'drawingml.chart+xml' in ct, 'rel_ok': 'relationships/chart' in rels}
if charts:
    x = z.read(charts[0]).decode()
    out['titles'] = re.findall(r'<a:t>([^<]*)</a:t>', x)[:1]
    out['vals'] = re.findall(r'<c:v>([^<]*)</c:v>', x)
    out['kind'] = re.search(r'<c:(\\w+Chart)>', x).group(1)
print(json.dumps(out))`;
const inspect = (p: string) => JSON.parse(execFileSync('python3', ['-I', '-c', PY, p]).toString());
const buf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;

describe('biểu đồ ↔ DOCX', () => {
  it('chèn biểu đồ vào tệp đã mở → phần chart mới; LibreOffice mở được; đọc lại thành span.chart có spec', async () => {
    const f = await readDocx(buf(new Uint8Array(readFileSync(join(FIX, 'sample1.docx')))));
    const spec = { ...DEFAULT_CHART, type: 'line' as const, title: 'Tiến độ', cats: ['T1', 'T2', 'T3'], series: [{ name: 'Kế hoạch', values: [10, 20, 30] }, { name: 'Thực tế', values: [8, 22, 27] }], w: 480, h: 280 };
    const html = f.html + `<p>Biểu đồ: ${chartHtml(spec, [])}</p>`;
    const bytes = await writeDocx({ ...(f as unknown as DocxModel), html });
    const p = join(OUT, 'docx-chart.docx'); writeFileSync(p, bytes);
    const r = inspect(p);
    expect(r.charts.length).toBe(1); expect(r.nchart_in_doc).toBeGreaterThan(0); expect(r.ct_ok).toBe(true); expect(r.rel_ok).toBe(true);
    expect(r.kind).toBe('lineChart'); expect(r.titles).toEqual(['Tiến độ']); expect(r.vals).toContain('27');
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, p], { stdio: 'ignore', timeout: 90000 });
    expect(execFileSync('pdftotext', [join(OUT, 'docx-chart.pdf'), '-']).toString()).toContain('Tiến độ');
    // đọc lại
    const again = await readDocx(buf(bytes));
    const m = /<span [^>]*class="chart"[^>]*data-chart="([^"]+)"[^>]*data-kobj="(k\d+)"/.exec(again.html);
    expect(m).toBeTruthy();
    const sp = decodeSpec(m![1])!;
    expect(sp.type).toBe('line'); expect(sp.cats).toEqual(['T1', 'T2', 'T3']); expect(sp.series[1].values).toEqual([8, 22, 27]); expect(sp.title).toBe('Tiến độ');
    expect(again.unsupported).not.toContain('Biểu đồ');
    // ghi lại không sửa → giữ nguyên phần gốc (không sinh phần chart mới)
    const bytes2 = await writeDocx({ ...(again as unknown as DocxModel) });
    const p2 = join(OUT, 'docx-chart-keep.docx'); writeFileSync(p2, bytes2);
    const r2 = inspect(p2);
    expect(r2.charts).toEqual(r.charts);
  });
});
