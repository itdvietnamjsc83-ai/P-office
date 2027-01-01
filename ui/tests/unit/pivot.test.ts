// L6 (P2): PivotTable như Excel – dựng báo cáo (thu gọn/phác thảo/bảng, tổng phụ, tổng cuối, nhiều giá trị, % của tổng, lọc mục,
// vùng bộ lọc), ghi XLSX (pivotTable + pivotCacheDefinition + records, refreshOnLoad) và đọc lại mô hình từ poffice.json.
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { addField, fieldItems, defaultFn, renderPivot, writePivot, type Pivot, type PvCache } from '../../src/apps/sheet/pivot';
import { pivotXml, splitSrc } from '../../src/apps/sheet/pivot-xlsx';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';

const cache: PvCache = {
  fields: ['Vùng', 'Mặt hàng', 'Năm', 'Doanh thu'],
  recs: [['Bắc', 'Gạo', 2024, 100], ['Bắc', 'Cà phê', 2025, 50], ['Nam', 'Gạo', 2024, 70], ['Nam', 'Gạo', 2025, 30], ['Trung', 'Cà phê', 2025, 40], ['Bắc', 'Gạo', 2025, 20]],
  fmts: [undefined, undefined, undefined, undefined],
};
const mk = (x: Partial<Pivot> = {}): Pivot => ({ name: 'PivotTable1', src: "'Dữ liệu'!$A$1:$D$7", r: 2, c: 0, rows: [], cols: [], vals: [], filters: [], cache, ...x });
/** lưới chữ của báo cáo (hàng × cột) */
const grid = (p: Pivot) => {
  const rd = renderPivot(p);
  const out: string[][] = [];
  for (const x of rd.cells) { (out[x.r - rd.out.r0] ??= [])[x.c - rd.out.c0] = typeof x.v === 'number' ? String(Math.round(x.v * 1000) / 1000) : x.v; }
  return out.map((r) => Array.from(r, (v) => v ?? ''));
};

describe('Dựng báo cáo PivotTable như Excel', () => {
  it('chỗ dành sẵn khi chưa chọn trường; trường số mặc định Tổng, trường chữ Đếm; mục sắp xếp số trước, trống cuối', () => {
    const rd = renderPivot(mk());
    expect(rd.cells[0].v).toBe('PivotTable1');
    expect(rd.out).toEqual({ r0: 2, c0: 0, r1: 19, c1: 2 });
    expect(defaultFn(cache, 'Doanh thu')).toBe('sum');
    expect(defaultFn(cache, 'Vùng')).toBe('count');
    expect(fieldItems({ fields: ['a'], recs: [['x'], [''], [3], ['b'], [1]], fmts: [undefined] }, 'a')).toEqual([1, 3, 'b', 'x', '']);
  });
  it('thu gọn: Nhãn Hàng, tổng phụ ở đầu nhóm, Tổng Cuối; Năm ở cột có Nhãn Cột và cột Tổng Cuối', () => {
    const p = mk({ rows: [{ f: 'Vùng' }, { f: 'Mặt hàng' }], vals: [{ f: 'Doanh thu', fn: 'sum' }] });
    expect(grid(p)).toEqual([
      ['Nhãn Hàng', 'Tổng của Doanh thu'], ['Bắc', '170'], ['Cà phê', '50'], ['Gạo', '120'], ['Nam', '100'], ['Gạo', '100'], ['Trung', '40'], ['Cà phê', '40'], ['Tổng Cuối', '310'],
    ]);
    const q = mk({ rows: [{ f: 'Vùng' }], cols: [{ f: 'Năm' }], vals: [{ f: 'Doanh thu', fn: 'sum' }] });
    expect(grid(q)).toEqual([
      ['Tổng của Doanh thu', 'Nhãn Cột', '', ''], ['Nhãn Hàng', '2024', '2025', 'Tổng Cuối'], ['Bắc', '100', '70', '170'], ['Nam', '70', '30', '100'], ['Trung', '', '40', '40'], ['Tổng Cuối', '170', '140', '310'],
    ]);
  });
  it('dạng bảng: mỗi trường một cột, tổng phụ cuối nhóm "Tổng X"; tắt tổng phụ/tổng cuối', () => {
    const p = mk({ rows: [{ f: 'Vùng' }, { f: 'Mặt hàng' }], vals: [{ f: 'Doanh thu', fn: 'sum' }], layout: 'tabular' });
    expect(grid(p).slice(0, 4)).toEqual([['Vùng', 'Mặt hàng', 'Tổng của Doanh thu'], ['Bắc', 'Cà phê', '50'], ['', 'Gạo', '120'], ['Tổng Bắc', '', '170']]);
    const q = { ...p, subtotals: 'none' as const, grandRow: false };
    expect(grid(q)).toEqual([['Vùng', 'Mặt hàng', 'Tổng của Doanh thu'], ['Bắc', 'Cà phê', '50'], ['', 'Gạo', '120'], ['Nam', 'Gạo', '100'], ['Trung', 'Cà phê', '40']]);
  });
  it('nhiều giá trị (Σ Giá trị ở cột), Trung bình, % của Tổng Cuối', () => {
    const p = mk({ rows: [{ f: 'Vùng' }], vals: [{ f: 'Doanh thu', fn: 'sum' }, { f: 'Doanh thu', fn: 'average' }, { f: 'Doanh thu', fn: 'sum', show: 'pctGrand', name: 'Tỷ trọng' }] });
    const g = grid(p);
    expect(g[0]).toEqual(['Nhãn Hàng', 'Tổng của Doanh thu', 'Trung bình của Doanh thu', 'Tỷ trọng']);
    expect(g[1]).toEqual(['Bắc', '170', '56.667', '0.548']);
    expect(g[4]).toEqual(['Tổng Cuối', '310', '51.667', '1']);
  });
  it('lọc mục + sắp xếp giảm dần; vùng Bộ lọc phía trên báo cáo: (Tất cả) / một mục / (Nhiều mục)', () => {
    const p = mk({ rows: [{ f: 'Vùng', sort: 'desc' }], vals: [{ f: 'Doanh thu', fn: 'sum' }], hide: { Vùng: ['Trung'] } });
    expect(grid(p)).toEqual([['Nhãn Hàng', 'Tổng của Doanh thu'], ['Nam', '100'], ['Bắc', '170'], ['Tổng Cuối', '270']]);
    const f = mk({ r: 0, rows: [{ f: 'Vùng' }], vals: [{ f: 'Doanh thu', fn: 'sum' }], filters: [{ f: 'Năm' }] });
    let rd = renderPivot(f);
    expect(rd.top).toBe(2);
    expect(rd.cells.filter((x) => x.r === 0).map((x) => x.v)).toEqual(['Năm', '(Tất cả)']);
    rd = renderPivot({ ...f, hide: { Năm: ['2024'] } });
    expect(rd.cells.filter((x) => x.r === 0).map((x) => x.v)).toEqual(['Năm', '2025']);
    expect(rd.cells.find((x) => x.r === rd.out.r1 && x.c === 1)?.v).toBe(140);
  });
  it('addField: chữ → Hàng, số → Giá trị (Tổng của)', () => {
    const p = mk();
    addField(p, 'Vùng'); addField(p, 'Doanh thu');
    expect(p.rows.map((x) => x.f)).toEqual(['Vùng']);
    expect(p.vals).toEqual([{ f: 'Doanh thu', fn: 'sum' }]);
  });
});

describe('PivotTable ↔ XLSX', () => {
  it('splitSrc: trang có dấu cách, tên bảng', () => {
    expect(splitSrc("'Dữ liệu'!$A$1:$D$7")).toEqual({ sheet: 'Dữ liệu', ref: 'A1:D7' });
    expect(splitSrc('Data!A1:B2')).toEqual({ sheet: 'Data', ref: 'A1:B2' });
    expect(splitSrc('Bang1')).toEqual({ name: 'Bang1' });
  });
  it('pivotXml: vị trí, trường hàng/cột/giá trị, mục ẩn, hàm, % tổng, kiểu, refreshOnLoad', () => {
    const p = mk({ rows: [{ f: 'Vùng' }], cols: [{ f: 'Năm' }], vals: [{ f: 'Doanh thu', fn: 'average', show: 'pctGrand' }], hide: { 'Mặt hàng': ['Gạo'] }, style: 'PivotStyleMedium2', grandCol: false });
    const x = pivotXml(p, 3);
    expect(x.table).toContain('cacheId="3"');
    expect(x.table).toMatch(/<location ref="A3:B7" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"\/>/); // chỉ còn Cà phê: cột 2025, không cột Tổng Cuối
    expect(x.table).toContain('<rowFields count="1"><field x="0"/></rowFields>');
    expect(x.table).toContain('<colFields count="1"><field x="2"/></colFields>');
    expect(x.table).toContain('<dataField name="Trung bình của Doanh thu" fld="3" subtotal="average" showDataAs="percentOfTotal"');
    expect(x.table).toContain('rowGrandTotals="0"');
    expect(x.table).toContain('<pivotTableStyleInfo name="PivotStyleMedium2"');
    expect(x.table).toContain('<item x="1" h="1"/>'); // Mặt hàng: Cà phê(0), Gạo(1) ẩn
    expect(x.cache).toContain('refreshOnLoad="1"');
    expect(x.cache).toContain('<worksheetSource ref="A1:D7" sheet="Dữ liệu"/>');
    expect(x.cache).toContain('<cacheField name="Năm" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="2024" maxValue="2025" count="2"><n v="2024"/><n v="2025"/></sharedItems>');
    expect(x.records).toContain('count="6"');
    expect(x.records).toContain('<r><x v="0"/><x v="1"/><x v="0"/><n v="100"/></r>');
  });
  it('ghi XLSX có phần PivotTable chuẩn; đọc lại giữ mô hình; lưu lần hai thay phần cũ (không nhân đôi)', async () => {
    const data: SheetData = { name: 'Dữ liệu', cells: {}, setup: defaultSetup() };
    ['Vùng', 'Mặt hàng', 'Năm', 'Doanh thu'].forEach((h, j) => (data.cells[String.fromCharCode(65 + j) + 1] = { v: h }));
    cache.recs.forEach((r, i) => r.forEach((v, j) => (data.cells[String.fromCharCode(65 + j) + (i + 2)] = { v: String(v) })));
    const rep: SheetData = { name: 'Báo cáo', cells: {}, setup: defaultSetup() };
    const p = mk({ rows: [{ f: 'Vùng' }], vals: [{ f: 'Doanh thu', fn: 'sum' }] });
    writePivot(rep, p, renderPivot(p), (t) => t.length * 7);
    rep.slicers = [{ id: 's1', pv: 'PivotTable1', f: 'Năm', x: 300, y: 40, w: 180, h: 200 }];
    const buf = await writeXlsx([rep, data]);
    const zip = await JSZip.loadAsync(buf);
    const files = Object.keys(zip.files);
    expect(files).toContain('xl/pivotTables/pivotTable1.xml');
    expect(files).toContain('xl/pivotCache/pivotCacheDefinition1.xml');
    expect(files).toContain('xl/pivotCache/pivotCacheRecords1.xml');
    const wb = await zip.file('xl/workbook.xml')!.async('string');
    expect(wb).toMatch(/<pivotCaches><pivotCache cacheId="1" r:id="rId\d+"\/><\/pivotCaches>/);
    const ct = await zip.file('[Content_Types].xml')!.async('string');
    expect(ct).toContain('/xl/pivotTables/pivotTable1.xml');
    expect(await zip.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('string')).toContain('../pivotTables/pivotTable1.xml');
    const back = await readXlsx(buf);
    expect(back.unsupported).not.toContain('PivotTable');
    expect(back.book[0].pivots?.[0].name).toBe('PivotTable1');
    expect(back.book[0].pivots?.[0].cache.recs.length).toBe(6);
    expect(back.book[0].slicers?.[0].f).toBe('Năm');
    expect(back.book[0].cells.A4?.v).toBe('Bắc');
    // lưu lần hai trên gói cũ: vẫn đúng một bộ phần PivotTable
    const buf2 = await writeXlsx(back.book, { keep: back.keep });
    const z2 = await JSZip.loadAsync(buf2);
    expect(Object.keys(z2.files).filter((f) => /pivot(Tables|Cache)\/[^/]+\.xml$/.test(f)).length).toBe(3);
    expect((await z2.file('xl/workbook.xml')!.async('string')).match(/<pivotCache /g)?.length).toBe(1);
    // bỏ PivotTable rồi lưu: gỡ sạch phần cũ
    const b3 = back.book.map((s) => ({ ...s })); delete b3[0].pivots; delete b3[0].slicers;
    const z3 = await JSZip.loadAsync(await writeXlsx(b3, { keep: buf2 }));
    expect(Object.keys(z3.files).filter((f) => !z3.files[f].dir && /pivot/.test(f))).toEqual([]);
    expect(await z3.file('xl/workbook.xml')!.async('string')).not.toContain('pivotCache');
  });
});
