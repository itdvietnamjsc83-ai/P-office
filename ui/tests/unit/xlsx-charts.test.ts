/* Đợt 4d: biểu đồ P.Office ghi vào XLSX (chartN.xml, liên kết vùng nguồn) và đọc biểu đồ Excel thành biểu đồ sửa được; giữ nguyên khi không sửa */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { DEFAULT_CHART } from '../../src/apps/writer/chart';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const PY = `
import sys, json, zipfile, re
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1])
z = zipfile.ZipFile(sys.argv[1])
out = {'sheets': {}}
for ws in wb.worksheets:
    chs = []
    for ch in ws._charts:
        d = {'type': ch.tagname, 'title': None, 'series': []}
        if ch.title is not None and ch.title.tx is not None and ch.title.tx.rich is not None:
            d['title'] = ''.join(r.t for p in ch.title.tx.rich.p for r in (p.r or []))
        for s in ch.series:
            d['series'].append({'valref': s.val.numRef.f if s.val is not None and s.val.numRef is not None else None, 'catref': s.cat.strRef.f if s.cat is not None and s.cat.strRef is not None else None, 'n': s.val.numRef.numCache.ptCount if s.val is not None and s.val.numRef is not None and s.val.numRef.numCache is not None else None})
        chs.append(d)
    out['sheets'][ws.title] = chs
out['parts'] = sorted(n for n in z.namelist() if n.startswith('xl/charts/'))
out['ct'] = z.read('[Content_Types].xml').decode()
print(json.dumps(out, default=str))`;
const inspect = (p: string) => JSON.parse(execFileSync('python3', ['-I', '-c', PY, p]).toString());
const toPdf = (p: string) => { execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, p], { stdio: 'ignore', timeout: 90000 }); return execFileSync('pdftotext', ['-layout', p.replace(/\.xlsx$/, '.pdf'), '-']).toString(); };
const buf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;

describe('biểu đồ ↔ XLSX', () => {
  it('ghi biểu đồ mới có liên kết vùng nguồn; Excel/openpyxl đọc được, LibreOffice mở được, đọc lại giữ spec', async () => {
    const cells: SheetData['cells'] = { A1: { v: 'Quý' }, B1: { v: 'Doanh thu' }, A2: { v: 'Q1' }, B2: { v: '120' }, A3: { v: 'Q2' }, B3: { v: '150' }, A4: { v: 'Q3' }, B4: { v: '90' }, A5: { v: 'Q4' }, B5: { v: '200' } };
    const sd: SheetData = { name: 'Báo cáo', cells, setup: defaultSetup(), charts: [{
      spec: { ...DEFAULT_CHART, type: 'col', title: 'Doanh thu theo quý', cats: ['Q1', 'Q2', 'Q3', 'Q4'], series: [{ name: 'Doanh thu', values: [120, 150, 90, 200] }], w: 480, h: 300 },
      x: 40 + 96 * 3, y: 24 + 24, refs: { cat: "'Báo cáo'!$A$2:$A$5", ser: [{ name: "'Báo cáo'!$B$1", vals: "'Báo cáo'!$B$2:$B$5" }] },
    }] };
    const bytes = await writeXlsx([sd]);
    const p = join(OUT, 'chart-new.xlsx'); writeFileSync(p, bytes);
    const r = inspect(p);
    expect(r.parts.filter((x: string) => x.endsWith('.xml') && !x.includes('_rels'))).toEqual(['xl/charts/chart1.xml']);
    expect(r.ct).toContain('drawingml.chart+xml');
    const ch = r.sheets['Báo cáo'][0];
    expect(ch.type).toBe('barChart');
    expect(ch.title).toBe('Doanh thu theo quý');
    expect(ch.series[0].valref).toBe("'Báo cáo'!$B$2:$B$5");
    expect(ch.series[0].catref).toBe("'Báo cáo'!$A$2:$A$5");
    expect(ch.series[0].n).toBe(4);
    expect(toPdf(p)).toContain('Doanh thu');
    const back = await readXlsx(buf(bytes));
    const c2 = back.book[0].charts![0];
    expect(c2.spec.type).toBe('col'); expect(c2.spec.cats).toEqual(['Q1', 'Q2', 'Q3', 'Q4']); expect(c2.spec.series[0].values).toEqual([120, 150, 90, 200]);
    expect(c2.refs?.ser[0].vals).toBe("'Báo cáo'!$B$2:$B$5");
    expect(c2.raw).toBeTruthy();
  });

  it('tệp Excel có biểu đồ: đọc thành biểu đồ sửa được; lưu lại không sửa → giữ nguyên phần gốc; sửa số liệu → phần biểu đồ mới', async () => {
    const src = readFileSync(join(FIX, 'sample2.xlsx'));
    const f = await readXlsx(buf(new Uint8Array(src)));
    const si = f.book.findIndex((s) => s.charts?.length);
    expect(si).toBeGreaterThanOrEqual(0);
    const ch = f.book[si].charts![0];
    expect(ch.spec.type).toBe('col');
    expect(ch.spec.series.length).toBeGreaterThan(0);
    expect(ch.spec.cats.length).toBeGreaterThan(1);
    expect(f.unsupported).not.toContain('Biểu đồ');
    // lưu không sửa
    const out1 = await writeXlsx(f.book, { keep: f.keep });
    const p1 = join(OUT, 'chart-keep.xlsx'); writeFileSync(p1, out1);
    const r1 = inspect(p1);
    expect(r1.parts.filter((x: string) => x.endsWith('.xml') && !x.includes('_rels'))).toEqual(['xl/charts/chart1.xml']);
    const z1 = execFileSync('python3', ['-I', '-c', 'import sys,zipfile;print(zipfile.ZipFile(sys.argv[1]).read("xl/charts/chart1.xml").decode()[:60])', p1]).toString();
    const z0 = execFileSync('python3', ['-I', '-c', 'import sys,zipfile;print(zipfile.ZipFile(sys.argv[1]).read("xl/charts/chart1.xml").decode()[:60])', join(FIX, 'sample2.xlsx')]).toString();
    expect(z1).toBe(z0);
    // sửa số liệu → biểu đồ mới
    const edited = f.book.map((s, i) => (i === si ? { ...s, charts: [{ spec: { ...ch.spec, type: 'pie' as const, series: [{ name: ch.spec.series[0].name, values: ch.spec.series[0].values.map((v) => v + 1) }] }, x: ch.x, y: ch.y }] } : s));
    const out2 = await writeXlsx(edited, { keep: f.keep });
    const p2 = join(OUT, 'chart-edit.xlsx'); writeFileSync(p2, out2);
    const r2 = inspect(p2);
    const chs = Object.values(r2.sheets).flat() as { type: string }[];
    expect(chs.length).toBe(1);
    expect(chs[0].type).toBe('pieChart');
    expect(toPdf(p2).length).toBeGreaterThan(10);
  });
});
