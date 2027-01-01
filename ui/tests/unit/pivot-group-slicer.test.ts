// Nhóm trường ngày/số của PivotTable; slicer ghi và đọc theo chuẩn Excel (slicers, slicerCaches, extLst, phần vẽ).
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { fieldItems, renderPivot, writePivot, type Pivot, type PvCache } from '../../src/apps/sheet/pivot';
import { autoGroup, groupField, groupItems, groupLabel, plainCache, regroup, serialOf, ungroupField } from '../../src/apps/sheet/pivot-group';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';

const S = serialOf;
const cache: PvCache = {
  fields: ['Ngày bán', 'Vùng', 'Giá'],
  recs: [[S(2024, 1, 5), 'Bắc', 12], [S(2024, 1, 20), 'Nam', 25], [S(2024, 8, 2), 'Bắc', 31], [S(2025, 1, 9), 'Trung', 48], [S(2025, 12, 31), 'Nam', 19]],
  fmts: ['date', undefined, undefined],
};
const mk = (x: Partial<Pivot> = {}): Pivot => structuredClone({ name: 'PivotTable1', src: "'Dữ liệu'!$A$1:$C$6", r: 2, c: 0, rows: [{ f: 'Ngày bán' }], cols: [], vals: [{ f: 'Giá', fn: 'sum' }], filters: [], cache, ...x });
const labels = (p: Pivot, f: string) => fieldItems(p.cache, f).map((v) => groupLabel(p.cache, f, v));

describe('Nhóm trường PivotTable', () => {
  it('đưa trường ngày nhiều năm vào Hàng: tự nhóm Năm, Quý, Tháng; tổng đúng theo tháng', () => {
    const p = mk();
    expect(autoGroup(p, 'Ngày bán')).toEqual(['months', 'quarters', 'years']);
    expect(p.rows.map((x) => x.f)).toEqual(['Năm (Ngày bán)', 'Quý (Ngày bán)', 'Ngày bán']);
    expect(labels(p, 'Ngày bán')).toEqual(['Tháng 1', 'Tháng 8', 'Tháng 12']);
    expect(labels(p, 'Quý (Ngày bán)')).toEqual(['Quý 1', 'Quý 3', 'Quý 4']);
    p.rows = [{ f: 'Ngày bán' }];
    const cells = renderPivot(p).cells, v = (t: string) => cells.find((x) => x.r === cells.find((y) => y.v === t)!.r && x.c === 1)!.v;
    expect(v('Tháng 1')).toBe(12 + 25 + 48); expect(v('Tổng Cuối')).toBe(135);
  });
  it('nhóm số theo khoảng, nhóm N ngày, mốc tự chọn có mục trước và sau mốc', () => {
    const p = mk({ rows: [{ f: 'Giá' }] });
    groupField(p, { f: 'Giá', by: 10, start: 10, end: 40 });
    expect(labels(p, 'Giá')).toEqual(['10-19', '20-29', '30-39', '>40']);
    const q = mk(); groupField(q, { f: 'Ngày bán', units: ['days'], days: 7, start: S(2024, 1, 1), end: S(2024, 12, 31) });
    expect(labels(q, 'Ngày bán').slice(0, 2)).toEqual(['01/01/2024 - 07/01/2024', '15/01/2024 - 21/01/2024']);
    expect(labels(q, 'Ngày bán').at(-1)).toBe('>31/12/2024');
  });
  it('bỏ nhóm trả lại đúng giá trị gốc; làm mới giữ cách nhóm và nới mốc tự động', () => {
    const p = mk(); autoGroup(p, 'Ngày bán');
    const c2 = regroup({ ...cache, recs: [...cache.recs, [S(2027, 3, 1), 'Bắc', 5]] }, p.cache);
    expect(groupItems(c2, 'Năm (Ngày bán)').map((x) => x.key).slice(1, -1)).toEqual([2024, 2025, 2026, 2027]);
    expect(plainCache(p.cache).recs).toEqual(cache.recs);
    ungroupField(p, 'Năm (Ngày bán)');
    expect(p.cache).toEqual(cache); expect(p.rows).toEqual([{ f: 'Ngày bán' }]);
  });
  it('trường có chữ xen lẫn không nhóm; một tháng thì giữ từng ngày', () => {
    const p = mk(); p.cache.recs[0][0] = 'chưa rõ'; expect(autoGroup(p, 'Ngày bán')).toBeNull();
    const q = mk(); q.cache.recs = q.cache.recs.slice(0, 2); expect(autoGroup(q, 'Ngày bán')).toBeNull();
  });
});

const book = (): SheetData[] => {
  const data: SheetData = { name: 'Dữ liệu', cells: {}, setup: defaultSetup(), tables: [{ r0: 0, c0: 0, r1: 5, c1: 2, name: 'BanHang', style: 'TableStyleMedium2', banded: true }] };
  cache.fields.forEach((h, j) => (data.cells['ABC'[j] + 1] = { v: h }));
  cache.recs.forEach((r, i) => r.forEach((v, j) => (data.cells['ABC'[j] + (i + 2)] = { v: String(v), ...(j ? {} : { s: { fmt: 'date' } }) })));
  data.slicers = [{ id: 'a', tbl: 'BanHang', f: 'Vùng', cap: 'Vùng', x: 300, y: 20, w: 180, h: 200, cols: 2, color: '#70AD47' }, { id: 'b', tbl: 'BanHang', f: 'Ngày bán', x: 500, y: 20, w: 180, h: 200 }];
  data.filter = { r0: 0, c0: 0, r1: 5, c1: 2, hide: { 0: ['05/01/2024'], 1: ['Nam'] } };
  const rep: SheetData = { name: 'Báo cáo', cells: {}, setup: defaultSetup() };
  const p = mk(); autoGroup(p, 'Ngày bán'); p.hide = { Vùng: ['Bắc'] };
  writePivot(rep, p, renderPivot(p), (t) => t.length * 7);
  rep.slicers = [{ id: 's1', pv: 'PivotTable1', f: 'Vùng', x: 300, y: 40, w: 180, h: 200 }, { id: 's2', pv: 'PivotTable1', f: 'Năm (Ngày bán)', x: 500, y: 40, w: 180, h: 200, color: '#ED7D31' }, { id: 's3', pv: 'PivotTable1', f: 'Vùng', cap: 'Vùng 2', x: 700, y: 40, w: 180, h: 200 }];
  return [rep, data];
};
const parts = async (b: Uint8Array) => { const z = await JSZip.loadAsync(b); return { z, names: Object.keys(z.files).filter((f) => !z.files[f].dir), t: (p: string) => z.file(p)!.async('string') }; };

describe('Slicer theo chuẩn Excel', () => {
  it('ghi đủ phần slicer, bộ nhớ đệm, khai báo ở trang tính và sổ; hai slicer cùng trường dùng chung bộ nhớ đệm', async () => {
    const buf = await writeXlsx(book()); const { names, t } = await parts(buf);
    expect(names.filter((n) => /slicerCache\d/.test(n)).length).toBe(4);
    expect(names.filter((n) => /slicers\/slicer\d/.test(n)).length).toBe(2);
    const wb = await t('xl/workbook.xml');
    expect(wb).toContain('{BBE1A952-AA13-448e-AADC-164F8A28A991}'); expect(wb).toContain('{46BE6895-7355-4a93-B00E-2C351335B9C9}');
    expect(wb.match(/<definedName name="Slicer_[^"]*">#N\/A</g)?.length).toBe(4);
    const s1 = await t('xl/slicers/slicer1.xml'); expect(s1.match(/cache="Slicer_Vùng"/g)?.length).toBe(2); expect(s1).toContain('style="SlicerStyleLight2"');
    const all = await Promise.all(names.filter((n) => /slicerCache\d/.test(n)).map(t));
    const vung = all.find((x) => x.includes('tabular') && x.includes('sourceName="Vùng"'))!;
    expect(vung).toContain('<items count="3"><i x="0"/><i x="1" s="1"/><i x="2" s="1"/></items>');
    const id = /pivotCacheId="(\d+)"/.exec(vung)![1]; expect(await t('xl/pivotCache/pivotCacheDefinition1.xml')).toContain(`<x14:pivotCacheDefinition pivotCacheId="${id}"/>`);
    // Năm: các năm không có dữ liệu sau khi lọc Vùng = Nam, Trung vẫn chọn, đánh dấu nd
    expect(all.find((x) => x.includes('sourceName="Năm (Ngày bán)"'))).toContain('<i x="0" s="1" nd="1"/>');
    expect(all.filter((x) => x.includes('tableSlicerCache')).map((x) => /column="(\d)"/.exec(x)![1]).sort()).toEqual(['1', '2']);
    const tb = await t('xl/tables/table1.xml'); expect(tb).toContain('<dateGroupItem year="2024" month="1" day="20" dateTimeGrouping="day"/>'); expect(tb).toContain('<filter val="Bắc"/><filter val="Trung"/>');
    if (process.env.OUT) (await import('node:fs')).writeFileSync(process.env.OUT, buf);
  });
  it('đọc lại từ phần chuẩn khi thiếu poffice.json: slicer của bảng vận hành được, bộ lọc còn nguyên', async () => {
    const { z } = await parts(await writeXlsx(book())); z.remove('xl/poffice.json');
    const back = await readXlsx(await z.generateAsync({ type: 'uint8array' }));
    const d = back.book[1];
    expect(d.slicers?.map((q) => [q.tbl, q.f, q.cap, q.cols, q.color, q.x, q.y, q.w, q.h])).toEqual([['BanHang', 'Vùng', 'Vùng', 2, '#70AD47', 300, 20, 180, 200], ['BanHang', 'Ngày bán', 'Ngày bán', undefined, undefined, 500, 20, 180, 200]]);
    expect(d.filter?.hide).toEqual({ 0: ['05/01/2024'], 1: ['Nam'] }); expect(d.pics).toBeUndefined();
    expect(Object.keys(back.names ?? {})).toEqual([]);
  });
  it('lưu nhiều lần ra cùng các phần slicer; xóa slicer thì gỡ sạch', async () => {
    let buf = await writeXlsx(book()); const first = await parts(buf);
    const pick = async (p: typeof first) => Object.fromEntries(await Promise.all(p.names.filter((n) => /slicer|drawing|pivotTable\d|table\d|worksheets\/sheet/.test(n)).sort().map(async (n) => [n, await p.t(n)])));
    const a = await pick(first);
    for (let i = 0; i < 3; i++) { const r = await readXlsx(buf); expect(r.unsupported).not.toContain('Slicer'); expect(r.book[0].slicers?.length).toBe(3); buf = await writeXlsx(r.book, { keep: r.keep, names: r.names }); }
    const p3 = await parts(buf), c = await pick(p3);
    expect(Object.keys(c)).toEqual(Object.keys(a));
    for (const n of Object.keys(a)) if (/slicer/.test(n)) expect(c[n]).toBe(a[n]);
    expect((await p3.t('xl/workbook.xml')).match(/Slicer_/g)?.length).toBe(4);
    const r = await readXlsx(buf); r.book.forEach((s) => { delete s.slicers; });
    const g = await parts(await writeXlsx(r.book, { keep: r.keep, names: r.names }));
    expect(g.names.filter((n) => /slicer/i.test(n))).toEqual([]);
    for (const n of ['xl/workbook.xml', '[Content_Types].xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']) expect(await g.t(n)).not.toMatch(/slicer/i);
  });
  it('slicer của PivotTable do Excel tạo giữ nguyên XML khi lưu, kể cả khi thêm slicer mới', async () => {
    const p = await parts(await writeXlsx(book())); p.z.remove('xl/poffice.json');
    p.z.file('xl/pivotCache/pivotCacheDefinition1.xml', (await p.t('xl/pivotCache/pivotCacheDefinition1.xml')).replace('refreshedBy="P.Office"', 'refreshedBy="Lan"'));
    const r = await readXlsx(await p.z.generateAsync({ type: 'uint8array' }));
    expect(r.unsupported).toContain('Slicer'); expect(r.book[0].slicers).toBeUndefined(); expect(r.book[0].pics?.map((x) => x.label)).toEqual(['Slicer “Vùng”', 'Slicer “Năm (Ngày bán)”', 'Slicer “Vùng 2”']);
    r.book[1].slicers!.push({ id: 'z', tbl: 'BanHang', f: 'Giá', x: 10, y: 300, w: 180, h: 200 });
    const g = await parts(await writeXlsx(r.book, { keep: r.keep, names: r.names }));
    expect(await g.t('xl/slicers/slicer1.xml')).toBe(await p.t('xl/slicers/slicer1.xml'));
    const wb = await g.t('xl/workbook.xml'); expect(wb.match(/<definedName name="Slicer_/g)?.length).toBe(5); expect(wb.match(/slicerCache r:id/g)?.length).toBe(5);
    expect((await g.t('xl/worksheets/sheet1.xml')).match(/slicerList/g)?.length).toBe(2);
    expect((await g.t('xl/drawings/drawing1.xml')).match(/sle:slicer /g)?.length).toBe(3);
  });
});
