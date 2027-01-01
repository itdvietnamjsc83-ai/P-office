// L4 (P2): Bảo vệ sổ làm việc (cấu trúc) và Cho phép sửa vùng như Excel – kiểm tra quyền sửa, ghi/đọc XLSX
// (workbookProtection lockStructure + SHA-512, protectedRanges), vùng dời theo khi chèn hàng.
import { describe, expect, it } from 'vitest';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { checkPassword, hashPassword, inEditRange, protViolation } from '../../src/apps/sheet/protect';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { shiftSheet } from '../../src/apps/sheet/shift';

const mk = (): SheetData => ({
  name: 'S1', setup: defaultSetup(), cells: { A1: { v: '1' }, B2: { v: '2' }, D4: { v: '4' } }, protected: true, prot: { allow: ['selectLockedCells', 'selectUnlockedCells'] },
  editRanges: [{ title: 'Nhap', refs: [{ r0: 1, c0: 1, r1: 2, c1: 2 }] }, { title: 'Khoa', refs: [{ r0: 3, c0: 3, r1: 3, c1: 3 }], hash: hashPassword('abc', undefined, 10) }],
});

describe('Cho phép sửa vùng', () => {
  it('inEditRange: vùng không mật khẩu = sửa ngay; vùng mật khẩu cần mở khóa', () => {
    const s = mk();
    expect(inEditRange(s, 1, 1)).toBe('free');
    expect(inEditRange(s, 0, 0)).toBeNull();
    const er = inEditRange(s, 3, 3);
    expect(er && er !== 'free' && er.title).toBe('Khoa');
    expect(inEditRange(s, 3, 3, (t) => t === 'Khoa')).toBe('free');
    expect(checkPassword({ allow: [], hash: (er as { hash: never }).hash }, 'abc')).toBe(true);
  });
  it('protViolation: ô khóa trong vùng cho phép thì sửa được, ngoài vùng thì bị chặn', () => {
    const s = mk();
    const can = (a: string) => a === 'B2';
    const n1 = { ...s, cells: { ...s.cells, B2: { v: '20' } } };
    expect(protViolation(s, n1, ['B2'], can)).toBeNull();
    const n2 = { ...s, cells: { ...s.cells, A1: { v: '10' } } };
    expect(protViolation(s, n2, ['A1'], can)).toMatch(/bảo vệ/);
    const n3 = { ...s, editRanges: [] };
    expect(protViolation(s, n3, [], can)).toMatch(/bảo vệ/); // không sửa danh sách vùng khi đang bảo vệ
  });
  it('chèn hàng phía trên: vùng dời xuống', () => {
    const s = mk(); shiftSheet(s, 'row', 0, 2);
    expect(s.editRanges![0].refs[0]).toEqual({ r0: 3, c0: 1, r1: 4, c1: 2 });
  });
});

describe('XLSX', () => {
  it('ghi/đọc workbookProtection (cấu trúc, mật khẩu SHA-512) và protectedRanges', async () => {
    const s = mk();
    const wbProt = { allow: [], hash: hashPassword('sổ', undefined, 10) };
    const out = await writeXlsx([s, { name: 'S2', cells: {}, setup: defaultSetup() }], { names: {}, active: 0, wbProt });
    const f = await readXlsx(out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer);
    expect(f.wbProt?.hash?.value).toBe(wbProt.hash.value);
    expect(checkPassword(f.wbProt!, 'sổ')).toBe(true);
    const r = f.book[0];
    expect(r.editRanges?.map((x) => [x.title, x.refs, !!x.hash])).toEqual([['Nhap', [{ r0: 1, c0: 1, r1: 2, c1: 2 }], false], ['Khoa', [{ r0: 3, c0: 3, r1: 3, c1: 3 }], true]]);
    const f2 = await readXlsx((await writeXlsx(f.book, { names: {}, active: 0, wbProt: null })).buffer as ArrayBuffer);
    expect(f2.wbProt).toBeUndefined();
  });
});
