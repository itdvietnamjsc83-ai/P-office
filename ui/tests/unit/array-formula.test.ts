// Công thức mảng {=…}: đọc, tính lại, ghi đúng vùng kết quả; công thức gõ trong P.Office cần tính mảng thì ghi thành công thức mảng để Excel ra cùng số
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { getValue, needsArray, type Book } from '../../src/apps/formula';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';

const api = (book: SheetData[]): Book => ({ names: book.map((s) => s.name), raw: (s, a) => book[s]?.cells[a]?.v ?? '', isArray: (s, a) => !!book[s]?.cells[a]?.arr, cached: (s, a) => book[s]?.cells[a]?.cv });
const save = async (book: SheetData[]) => {
  const b = api(book); const buf = await writeXlsx(book, { cellValue: (i, a) => { try { return getValue(b, i, a); } catch (e) { return { err: (e as Error).message }; } }, needsArray: (i, a) => needsArray(b, i, a) });
  return { buf, xml: await (await JSZip.loadAsync(buf)).file('xl/worksheets/sheet1.xml')!.async('string') };
};
const cells = (o: Record<string, string>) => Object.fromEntries(Object.entries(o).map(([k, v]) => [k, { v }]));
const F = (xml: string, a: string) => new RegExp(`<c r="${a}"[^>]*>(<f.*?</f>)?`).exec(xml)?.[1] ?? '';

describe('công thức mảng', () => {
  it('công thức gõ trong P.Office: chỉ những công thức cần tính mảng mới ghi t="array"', async () => {
    const S = { name: 'A', setup: defaultSetup(), cells: cells({ A1: '1', A2: '2', A3: '3', B1: '10', B2: '20', B3: '30', C1: '=MAX(IF(A1:A3>1,B1:B3))', C2: '=SUM(A1:A3*B1:B3)', C3: '=SUMPRODUCT((A1:A3>1)*B1:B3)', C4: '=SUM(A1:A3)', C5: '=SUM(COUNTIF(A1:A3,{1,2}))', C6: '=IF(A1>0,A2,A3)', C7: '=SUM(LARGE(B1:B3,{1,2}))', C8: '=LOOKUP(2,1/(A1:A3<3),B1:B3)' }) } as unknown as SheetData;
    const { xml } = await save([S]);
    expect(['C1', 'C2', 'C3', 'C4', 'C5', 'C6', 'C7', 'C8'].map((a) => F(xml, a).includes('t="array"'))).toEqual([true, true, false, false, false, false, false, false]);
    expect([/r="C1"[^>]*>.*?<v>(\d+)/.exec(xml)?.[1], /r="C2"[^>]*>.*?<v>(\d+)/.exec(xml)?.[1], /r="C8"[^>]*>.*?<v>(\d+)/.exec(xml)?.[1]]).toEqual(['30', '140', '20']);
  });
  it('mảng nhiều ô: mở, sửa nguồn thì tính lại, lưu giữ nguyên vùng; sửa một ô trong vùng thì tách ra', async () => {
    const S = { name: 'A', setup: defaultSetup(), cells: { ...cells({ A1: '1', B1: '2', C1: '3' }), E1: { v: '=TRANSPOSE(A1:C1)', arr: { r: 3, c: 1 } }, E2: { v: '=INDEX(TRANSPOSE(A1:C1),2,1)' }, E3: { v: '=INDEX(TRANSPOSE(A1:C1),3,1)' }, G1: { v: '=FILTER(A1:C1,A1:C1>1)', arr: { r: 1, c: 2, vals: ['3'] }, cv: '2' }, H1: { v: '3' } } } as unknown as SheetData;
    const one = await save([S]); expect(F(one.xml, 'E1')).toBe('<f t="array" ref="E1:E3">TRANSPOSE(A1:C1)</f>'); expect([F(one.xml, 'E2'), F(one.xml, 'E3')]).toEqual(['', '']); expect(F(one.xml, 'G1')).toContain('ref="G1:H1"');
    const X = await readXlsx(one.buf.slice().buffer as ArrayBuffer), s = X.book[0]; s.cells.C1 = { v: '9' }; const b = api(X.book);
    expect(['E1', 'E2', 'E3'].map((a) => getValue(b, 0, a))).toEqual([1, 2, 9]);
    const two = await save(X.book); expect(F(two.xml, 'E1')).toContain('ref="E1:E3"'); expect(F(two.xml, 'G1')).toContain('ref="G1:H1"');
    s.cells.E2 = { v: '7' }; const three = await save(X.book); expect(F(three.xml, 'E1')).toContain('ref="E1"'); expect(F(three.xml, 'E3')).toContain('INDEX(TRANSPOSE');
  });
});
