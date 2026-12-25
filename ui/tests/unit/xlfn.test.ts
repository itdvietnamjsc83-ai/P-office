import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { defaultSetup } from '../../src/apps/sheet/model';
import { fromXlfn, toXlfn } from '../../src/apps/sheet/xlfn';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';

describe('tiền tố _xlfn. của hàm mới trong XLSX', () => {
  it('thêm khi ghi, bỏ khi đọc; chuỗi và tên trang giữ nguyên', () => {
    expect(toXlfn('IFS(A1>5,"IFS(",TRUE,XLOOKUP(A1,\'IFNA(\'!A:A,B:B))+SUM(1)')).toBe('_xlfn.IFS(A1>5,"IFS(",TRUE,_xlfn.XLOOKUP(A1,\'IFNA(\'!A:A,B:B))+SUM(1)');
    expect(toXlfn('SORT(FILTER(A1:A9,B1:B9>0))+NETWORKDAYS.INTL(1,2)')).toBe('_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A9,B1:B9>0))+NETWORKDAYS.INTL(1,2)');
    for (const f of ['STDEV.S(A1:A3)', 'SORT(A1:A3)', 'TEXTJOIN("_xlfn.",TRUE,A1)', 'MYIFS(1)']) expect(fromXlfn(toXlfn(f))).toBe(f);
    expect(fromXlfn('_xlfn.LET(_xlpm.x,1,_xlpm.x)')).toBe('_xlfn.LET(_xlpm.x,1,_xlpm.x)'); expect(toXlfn('_xlfn.LET(_xlpm.x,1)')).toBe('_xlfn.LET(_xlpm.x,1)');
  });
  it('ghi rồi đọc lại một sổ', async () => {
    const buf = await writeXlsx([{ name: 'S', setup: defaultSetup(), cells: { A1: { v: '=IFNA(XLOOKUP(1,B1:B2,C1:C2),"x")' } } } as never], { names: { T: '=TEXTJOIN(",",TRUE,S!A1)' } });
    const z = await JSZip.loadAsync(buf), x = (p: string) => z.file(p)!.async('string'); expect(await x('xl/worksheets/sheet1.xml')).toContain('_xlfn.IFNA(_xlfn.XLOOKUP('); expect(await x('xl/workbook.xml')).toContain('_xlfn.TEXTJOIN(');
    const r = await readXlsx(buf.buffer as ArrayBuffer); expect(r.book[0].cells.A1.v).toBe('=IFNA(XLOOKUP(1,B1:B2,C1:C2),"x")'); expect(r.names?.T).toBe('TEXTJOIN(",",TRUE,S!A1)');
  });
});
