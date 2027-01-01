/* Đợt 4c: bảng, biểu đồ, nhận xét, liên kết, ẩn đối tượng, kích thước 4:3 – ghi PPTX mới và đọc lại; sửa bảng/biểu đồ trong tệp đã mở */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readPptx } from '../../src/apps/slide/pptx-read';
import { writePptx } from '../../src/apps/slide/pptx-write';
import { defaultMaster, makeLayouts, newTransition, uid, type SlideT } from '../../src/apps/slide/model';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const hf = { date: false, dateAuto: true, dateFixed: '', num: true, footer: false, footerText: '', notOnTitle: true };
const S = (p: Partial<SlideT> & { title: string }): SlideT => ({ id: uid(), layout: 'content', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition(), ...p });
const PY = `
import sys, json, zipfile, re
from pptx import Presentation
from pptx.util import Emu
prs = Presentation(sys.argv[1])
z = zipfile.ZipFile(sys.argv[1])
out = {'w': prs.slide_width, 'h': prs.slide_height, 'slides': []}
for s in prs.slides:
    d = {'tables': [], 'charts': [], 'links': [], 'hidden': []}
    for sh in s.shapes:
        if sh.has_table: d['tables'].append([[c.text for c in r.cells] for r in sh.table.rows])
        if sh.has_chart:
            ch = sh.chart; p = ch.plots[0]
            d['charts'].append({'type': str(ch.chart_type), 'cats': list(p.categories), 'series': [(x.name, list(x.values)) for x in p.series], 'title': ch.chart_title.text_frame.text if ch.has_title else ''})
        if sh.click_action.hyperlink.address: d['links'].append(sh.click_action.hyperlink.address)
        el = sh._element; nv = el.find('.//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr')
        if nv is not None and nv.get('hidden') == '1': d['hidden'].append(sh.name)
        act = nv.find('{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick') if nv is not None else None
        if act is not None and act.get('action'): d['links'].append(act.get('action'))
    out['slides'].append(d)
out['comments'] = [n for n in z.namelist() if n.startswith('ppt/comments/') and n.endswith('.xml')]
out['cmtxml'] = z.read(out['comments'][0]).decode() if out['comments'] else ''
out['authors'] = z.read('ppt/commentAuthors.xml').decode() if 'ppt/commentAuthors.xml' in z.namelist() else ''
out['charts_parts'] = [n for n in z.namelist() if n.startswith('ppt/charts/') and n.endswith('.xml')]
print(json.dumps(out, default=str))`;
const inspect = (p: string) => JSON.parse(execFileSync('python3', ['-I', '-c', PY, p]).toString());

describe('PPTX đối tượng (Đợt 4c)', () => {
  it('ghi tệp mới 4:3 có bảng, biểu đồ, nhận xét, liên kết, đối tượng ẩn; python-pptx + LibreOffice + P.Office đọc lại đúng', async () => {
    const tbl = { id: 't1', kind: 'table' as const, x: 80, y: 160, w: 800, h: 120, fill: '#9D174D', stroke: '#94a3b8', rows: [['Hạng mục', 'Kế hoạch', 'Thực hiện'], ['Writer', '100', '95'], ['Sheet', '100', '90']], colW: [0.5, 0.25, 0.25], hdr: true, textSize: 14, name: 'Bảng 1' };
    const chart = { id: 'c1', kind: 'chart' as const, x: 100, y: 120, w: 760, h: 400, fill: 'transparent', stroke: 'transparent', name: 'Biểu đồ 1', chart: { type: 'col' as const, title: 'Tiến độ', cats: ['Q1', 'Q2', 'Q3'], series: [{ name: 'KH', values: [10, 20, 30] }, { name: 'TH', values: [8, 18, 33] }], legend: 'bottom' as const, labels: true, grid: true, palette: 'default' as const, w: 560, h: 320 } };
    const pie = { ...chart, id: 'c2', name: 'Biểu đồ 2', y: 300, h: 200, chart: { ...chart.chart, type: 'pie' as const, title: 'Cơ cấu' } };
    const slides: SlideT[] = [
      S({ title: 'Trang đầu', layout: 'title', body: 'Phụ đề', shapes: [{ id: 'r1', kind: 'rect', x: 600, y: 400, w: 200, h: 80, fill: '#fbeaf1', stroke: '#9D174D', text: 'Tới trang 3', name: 'Nút', href: 'slide:3' }, { id: 'r2', kind: 'rect', x: 100, y: 400, w: 200, h: 80, fill: '#fbeaf1', stroke: '#9D174D', text: 'Web', name: 'Web', href: 'https://example.com/' }, { id: 'r3', kind: 'ellipse', x: 350, y: 400, w: 100, h: 80, fill: '#e3f0f9', stroke: '#3C81B5', name: 'Ẩn', hidden: true }],
        comments: [{ id: 'cm1', author: 'Dũng', text: 'Cần thêm số liệu quý 4.', time: '2026-12-15T21:00:00.000Z', x: 40, y: 20, replies: [{ author: 'Lan', text: 'Đã bổ sung.', time: '2026-12-15T21:10:00.000Z' }] }] }),
      S({ title: 'Bảng số liệu', shapes: [tbl] }),
      S({ title: 'Biểu đồ', layout: 'titleOnly', shapes: [chart, pie], comments: [{ id: 'cm2', author: 'Dũng', text: 'Đổi sang biểu đồ đường?', time: '2026-12-15T21:05:00.000Z', x: 300, y: 100 }] }),
    ];
    const bytes = await writePptx({ slides, master: { ...defaultMaster }, layouts: makeLayouts(), hf, title: 'Đối tượng', canvas: { w: 960, h: 720 } });
    const p = join(OUT, 'objects.pptx'); writeFileSync(p, bytes);
    const j = inspect(p);
    expect(Math.round(j.w / j.h * 100) / 100).toBe(1.33);
    expect(j.slides[1].tables[0]).toEqual(tbl.rows);
    expect(j.slides[2].charts).toHaveLength(2);
    expect(j.slides[2].charts[0].cats).toEqual(['Q1', 'Q2', 'Q3']); expect(j.slides[2].charts[0].series).toEqual([['KH', [10, 20, 30]], ['TH', [8, 18, 33]]]); expect(j.slides[2].charts[0].title).toBe('Tiến độ');
    expect(j.slides[2].charts[1].type).toMatch(/PIE/);
    expect(j.slides[0].links).toEqual(expect.arrayContaining(['https://example.com/', 'ppaction://hlinksldjump']));
    expect(j.slides[0].hidden).toEqual(['Ẩn']);
    expect(j.comments).toHaveLength(2); expect(j.cmtxml).toContain('Cần thêm số liệu quý 4.'); expect(j.cmtxml).toContain('↳ Đã bổ sung.'); expect(j.authors).toContain('name="Dũng"'); expect(j.authors).toContain('name="Lan"');
    // LibreOffice
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, p], { stdio: 'ignore', timeout: 120000 });
    const txt = execFileSync('pdftotext', [join(OUT, 'objects.pdf'), '-']).toString();
    expect(txt).toContain('Hạng mục'); expect(txt).toContain('Tiến độ');
    // P.Office đọc lại
    const f = await readPptx(bytes);
    expect(f.canvas).toMatchObject({ w: 960, h: 720 });
    const t2 = f.slides[1].shapes.find((x) => x.kind === 'table')!;
    expect(t2.rows).toEqual(tbl.rows); expect(t2.hdr).toBe(true); expect(t2.colW!.map((v) => Math.round(v * 100))).toEqual([50, 25, 25]);
    const c2 = f.slides[2].shapes.find((x) => x.kind === 'chart')!;
    expect(c2.chart?.series).toEqual(chart.chart.series); expect(c2.chart?.title).toBe('Tiến độ'); expect(c2.chart?.labels).toBe(true);
    expect(f.slides[2].shapes.filter((x) => x.kind === 'chart')[1].chart?.type).toBe('pie');
    expect(f.slides[0].shapes.find((x) => x.name === 'Nút')?.href).toBe('slide:3');
    expect(f.slides[0].shapes.find((x) => x.name === 'Web')?.href).toBe('https://example.com/');
    expect(f.slides[0].shapes.find((x) => x.name === 'Ẩn')?.hidden).toBe(true);
    expect(f.slides[0].comments?.map((c) => c.author + ':' + c.text)).toEqual(['Dũng:Cần thêm số liệu quý 4.', 'Lan:↳ Đã bổ sung.']);
    expect(f.slides[2].comments).toHaveLength(1);
  });
  it('tệp đã mở: sửa ô bảng và số liệu biểu đồ → ghi lại sinh bảng/biểu đồ mới; bảng không sửa giữ XML gốc', async () => {
    const f = await readPptx(readFileSync(join(FIX, 'sample1.pptx')));
    const s3 = f.slides[2], s4 = f.slides[3];
    const tbl = s3.shapes.find((x) => x.kind === 'table')!;
    tbl.rows = tbl.rows!.map((r) => [...r]); tbl.rows[1][2] = '99';
    const ch = s4.shapes.find((x) => x.kind === 'chart')!;
    ch.chart = { ...ch.chart!, series: [{ name: 'Tiến độ', values: [25, 50, 75, 100] }], type: 'line' };
    const bytes = await writePptx({ ...f, hf: f.hf });
    const p = join(OUT, 'sample1-objects.pptx'); writeFileSync(p, bytes);
    const j = inspect(p);
    expect(j.slides[2].tables[0][1]).toEqual(['Writer', '100', '99']);
    expect(j.slides[3].charts[0].series).toEqual([['Tiến độ', [25, 50, 75, 100]]]); expect(j.slides[3].charts[0].type).toMatch(/LINE/);
    // tệp gốc không sửa: giữ graphicFrame gốc (a:tbl có tableStyleId của python-pptx)
    const f2 = await readPptx(readFileSync(join(FIX, 'sample1.pptx')));
    const same = await writePptx({ ...f2 });
    writeFileSync(join(OUT, 'sample1-same.pptx'), same);
    const j2 = inspect(join(OUT, 'sample1-same.pptx'));
    expect(j2.slides[2].tables[0]).toEqual([['Hạng mục', 'Kế hoạch', 'Thực hiện'], ['Writer', '100', '95'], ['Sheet', '100', '90']]);
    expect(j2.charts_parts.length).toBe(1);
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, p], { stdio: 'ignore', timeout: 120000 });
    expect(execFileSync('pdftotext', [join(OUT, 'sample1-objects.pdf'), '-']).toString()).toContain('99');
  });
});
