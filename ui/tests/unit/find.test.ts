import { describe, it, expect } from 'vitest';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { findAll, nextHit, parseGoto, refLabel, replaceText, specialCells, wildRegex, type FindCtx, type FindOpts, type GsCtx } from '../../src/apps/sheet/find';
import { XL_COLS, XL_ROWS } from '../../src/apps/formula';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import JSZip from 'jszip';

const sd = (name: string, cells: SheetData['cells'], extra: Partial<SheetData> = {}): SheetData => ({ name, cells, setup: defaultSetup(), ...extra });
const O = (x: Partial<FindOpts>): FindOpts => ({ what: '', within: 'sheet', by: 'rows', look: 'formulas', matchCase: false, whole: false, fmt: null, ...x });

describe('Tìm và chọn (S22)', () => {
  it('ký tự đại diện như Excel: * ? và ~', () => {
    expect(wildRegex('Hà*i', false, false).test('hà nội')).toBe(true);
    expect(wildRegex('T?ng', false, true).test('Tổng')).toBe(true);
    expect(wildRegex('T?ng', false, true).test('Tổng cộng')).toBe(false);
    expect(wildRegex('5~*', false, true).test('5*')).toBe(true);
    expect(wildRegex('5~*', false, true).test('52')).toBe(false);
    expect(wildRegex('a~?', false, true).test('a?')).toBe(true);
    expect(wildRegex('(1+1)', false, false).test('=SUM(1+1)')).toBe(true);
    expect(wildRegex('ABC', true, false).test('abc')).toBe(false);
  });

  it('thay thế: mọi chỗ khớp, khớp toàn bộ ô, ký tự đại diện, chữ hoa/thường', () => {
    expect(replaceText('=SUM(A1:A5)+sum(B1)', { what: 'sum', matchCase: false, whole: false }, 'AVERAGE')).toEqual({ out: '=AVERAGE(A1:A5)+AVERAGE(B1)', n: 2 });
    expect(replaceText('=SUM(A1)+sum(B1)', { what: 'sum', matchCase: true, whole: false }, 'MAX')).toEqual({ out: '=SUM(A1)+MAX(B1)', n: 1 });
    expect(replaceText('Hà Nội', { what: 'Hà*', matchCase: false, whole: true }, 'HN')).toEqual({ out: 'HN', n: 1 });
    expect(replaceText('Hà Nội 2', { what: 'Hà Nội', matchCase: false, whole: true }, 'HN')).toEqual({ out: 'Hà Nội 2', n: 0 });
    expect(replaceText('giá $5', { what: '$', matchCase: false, whole: false }, '$$')).toEqual({ out: 'giá $$5', n: 1 });
  });

  it('Tìm tất cả: theo hàng/cột, trong vùng chọn, Giá trị bỏ ô ẩn, Ghi chú, cả sổ, theo định dạng', () => {
    const book = [
      sd('A', { A1: { v: 'táo' }, B1: { v: 'Táo xanh' }, A2: { v: '=B1&"!"' }, C3: { v: 'lê', note: 'táo ghi chú' }, D4: { v: '1234', s: { fmt: 'number0', b: true } } }, { colW: { 1: 0 } }),
      sd('B', { A1: { v: 'táo B' } }),
    ];
    const ctx: FindCtx = { book, text: (si, a) => (a === 'A2' && si === 0 ? 'Táo xanh!' : a === 'D4' ? '1.234' : book[si].cells[a]?.v ?? ''), hiddenRow: () => false, hiddenCol: (si, c) => book[si].colW?.[c] === 0 };
    expect(findAll(ctx, O({ what: 'táo' }), 0).map((h) => h.a)).toEqual(['A1', 'B1']);
    expect(findAll(ctx, O({ what: 'táo', by: 'cols' }), 0).map((h) => h.a)).toEqual(['A1', 'B1']);
    expect(findAll(ctx, O({ what: 'táo', look: 'values' }), 0).map((h) => h.a)).toEqual(['A1', 'A2']); // B1 ở cột ẩn
    expect(findAll(ctx, O({ what: 'táo', look: 'notes' }), 0).map((h) => h.a)).toEqual(['C3']);
    expect(findAll(ctx, O({ what: 'táo', whole: true }), 0).map((h) => h.a)).toEqual(['A1']);
    expect(findAll(ctx, O({ what: 'táo', within: 'book' }), 0).map((h) => `${h.si}!${h.a}`)).toEqual(['0!A1', '0!B1', '1!A1']);
    expect(findAll(ctx, O({ what: 'táo' }), 0, { r0: 0, c0: 1, r1: 5, c1: 3 }).map((h) => h.a)).toEqual(['B1']);
    expect(findAll(ctx, O({ what: '1.234', look: 'values' }), 0).map((h) => h.a)).toEqual(['D4']);
    expect(findAll(ctx, O({ what: '', fmt: { b: true } }), 0).map((h) => h.a)).toEqual(['D4']);
    expect(findAll(ctx, O({ what: '*', fmt: { b: true } }), 0).map((h) => h.a)).toEqual(['D4']);
  });

  it('Tìm tiếp: sau ô hiện hành, quay vòng, ngược lại, sang trang sau khi tìm cả sổ', () => {
    const hits = [{ si: 0, a: 'A1', r: 0, c: 0 }, { si: 0, a: 'C2', r: 1, c: 2 }, { si: 0, a: 'B5', r: 4, c: 1 }];
    expect(nextHit(hits, { si: 0, r: 1, c: 0 }, 'rows')?.a).toBe('C2');
    expect(nextHit(hits, { si: 0, r: 4, c: 1 }, 'rows')?.a).toBe('A1');
    expect(nextHit(hits, { si: 0, r: 1, c: 2 }, 'rows', true)?.a).toBe('A1');
    expect(nextHit(hits, { si: 0, r: 0, c: 0 }, 'rows', true)?.a).toBe('B5');
    expect(nextHit(hits, { si: 0, r: 0, c: 0 }, 'cols')?.a).toBe('B5');
    const book = [...hits, { si: 1, a: 'A1', r: 0, c: 0 }];
    expect(nextHit(book, { si: 0, r: 4, c: 1 }, 'rows', false, 2)).toMatchObject({ si: 1, a: 'A1' });
    expect(nextHit(book, { si: 1, r: 0, c: 0 }, 'rows', false, 2)).toMatchObject({ si: 0, a: 'A1' });
  });

  it('Đi tới: ô, vùng, cả cột/hàng, nhiều vùng, tên trang; nhãn tuyệt đối', () => {
    expect(parseGoto('e14')).toEqual({ sheet: undefined, rects: [{ r0: 13, c0: 4, r1: 13, c1: 4 }] });
    expect(parseGoto('$B$2:$A$1')?.rects[0]).toEqual({ r0: 0, c0: 0, r1: 1, c1: 1 });
    expect(parseGoto('C:E')?.rects[0]).toEqual({ r0: 0, r1: XL_ROWS - 1, c0: 2, c1: 4 });
    expect(parseGoto('5:7')?.rects[0]).toEqual({ r0: 4, r1: 6, c0: 0, c1: XL_COLS - 1 });
    expect(parseGoto("'Trang 2'!B5")).toEqual({ sheet: 'Trang 2', rects: [{ r0: 4, c0: 1, r1: 4, c1: 1 }] });
    expect(parseGoto('A1,C3:D4')?.rects.length).toBe(2);
    expect(parseGoto('khong hop le')).toBeNull();
    expect(refLabel({ r0: 0, c0: 0, r1: 4, c1: 2 }, 'Trang 1')).toBe("'Trang 1'!$A$1:$C$5");
    expect(refLabel({ r0: 0, c0: 2, r1: XL_ROWS - 1, c1: 2 })).toBe('$C:$C');
  });

  it('Đi tới đặc biệt: hằng số/công thức theo kiểu, ô trống, khác biệt theo hàng, tiền lệ/phụ thuộc, ĐDĐK/xác thực giống ô hiện hành', () => {
    const sheet = sd('S', {
      A1: { v: '1' }, B1: { v: 'chữ' }, C1: { v: '=A1*2' }, D1: { v: '=B1&"x"' }, E1: { v: '=1/0' },
      A2: { v: '2' }, B2: { v: '3' }, C2: { v: '=C1+B2' }, E2: { v: 'TRUE', note: 'n' },
    }, {
      cf: [{ r0: 0, c0: 0, r1: 1, c1: 0, type: 'gt', v: 1 }, { r0: 0, c0: 1, r1: 0, c1: 1, type: 'blank' }],
      valid: [{ r0: 0, c0: 0, r1: 1, c1: 0, list: ['1', '2'] }, { r0: 1, c0: 1, r1: 1, c1: 1, list: ['1', '2'] }, { r0: 1, c0: 4, r1: 1, c1: 4, list: ['x'] }],
    });
    const vals: Record<string, number | string | boolean | { err: string }> = { A1: 1, B1: 'chữ', C1: 2, D1: 'chữx', E1: { err: '#DIV/0!' }, A2: 2, B2: 3, C2: 5, E2: true };
    const ctx = (x: Partial<GsCtx> = {}): GsCtx => ({ sd: sheet, scope: { r0: 0, c0: 0, r1: 1, c1: 4 }, active: [0, 0], sel: [{ r0: 0, c0: 0, r1: 0, c1: 0 }], value: (a) => vals[a] ?? '', hiddenRow: () => false, hiddenCol: () => false, ...x });
    expect(specialCells('constants', {}, ctx())).toEqual(['A1', 'B1', 'E2', 'A2', 'B2'].sort(byRows));
    expect(specialCells('constants', { types: { num: true, text: false, logical: false, err: false } }, ctx())).toEqual(['A1', 'A2', 'B2']);
    expect(specialCells('formulas', { types: { num: false, text: false, logical: false, err: true } }, ctx())).toEqual(['E1']);
    expect(specialCells('formulas', { types: { num: true, text: false, logical: false, err: false } }, ctx())).toEqual(['C1', 'C2']);
    expect(specialCells('blanks', {}, ctx())).toEqual(['D2']);
    expect(specialCells('notes', {}, ctx())).toEqual(['E2']);
    // khác biệt theo hàng: so với cột của ô hiện hành (A)
    expect(specialCells('rowdiff', {}, ctx({ scope: { r0: 0, c0: 0, r1: 1, c1: 1 } }))).toEqual(['B1', 'B2']);
    expect(specialCells('coldiff', {}, ctx({ scope: { r0: 0, c0: 0, r1: 1, c1: 1 } }))).toEqual(['A2', 'B2']);
    // C2 = C1 + B2, C1 = A1*2
    expect(specialCells('precedents', { levels: 'direct' }, ctx({ sel: [{ r0: 1, c0: 2, r1: 1, c1: 2 }] }))).toEqual(['C1', 'B2']);
    expect(specialCells('precedents', { levels: 'all' }, ctx({ sel: [{ r0: 1, c0: 2, r1: 1, c1: 2 }] }))).toEqual(['A1', 'C1', 'B2']);
    expect(specialCells('dependents', { levels: 'direct' }, ctx({ sel: [{ r0: 0, c0: 0, r1: 0, c1: 0 }] }))).toEqual(['C1']);
    expect(specialCells('dependents', { levels: 'all' }, ctx({ sel: [{ r0: 0, c0: 0, r1: 0, c1: 0 }] }))).toEqual(['C1', 'C2']);
    expect(specialCells('cf', {}, ctx())).toEqual(['A1', 'B1', 'A2']);
    expect(specialCells('cf', { same: true }, ctx())).toEqual(['A1', 'A2']);
    expect(specialCells('valid', { same: true }, ctx())).toEqual(['A1', 'A2', 'B2']);
    expect(specialCells('valid', {}, ctx())).toEqual(['A1', 'A2', 'B2', 'E2']);
    expect(specialCells('visible', {}, ctx({ scope: { r0: 0, c0: 0, r1: 1, c1: 2 }, hiddenCol: (c) => c === 1, hiddenRow: (r) => r === 1 }))).toEqual(['A1', 'C1']);
  });

  it('Ngăn Chọn: đối tượng ẩn và tên mới lưu vào XLSX (cNvPr hidden/name), mở lại vẫn ẩn', async () => {
    const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
    const book = [sd('Ảnh', { A1: { v: 'x' } }, { pics: [{ id: 'p1', x: 10, y: 10, w: 40, h: 30, src: png, name: 'Logo công ty', hidden: true }, { id: 'p2', x: 80, y: 10, w: 40, h: 30, src: png, name: 'Ảnh 2' }] })];
    const out = await writeXlsx(book, { active: 0 });
    const zip = await JSZip.loadAsync(out);
    const dname = Object.keys(zip.files).find((f) => /xl\/drawings\/drawing\d+\.xml$/.test(f))!;
    const xml = await zip.file(dname)!.async('string');
    expect(xml).toMatch(/name="Logo công ty" hidden="1"/);
    const back = await readXlsx(out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer);
    expect(back.book[0].pics?.map((p) => [p.name, !!p.hidden])).toEqual([['Logo công ty', true], ['Ảnh 2', false]]);
  });
});
const byRows = (a: string, b: string) => { const p = /([A-Z]+)(\d+)/.exec(a)!, q = /([A-Z]+)(\d+)/.exec(b)!; return +p[2] - +q[2] || p[1].localeCompare(q[1]); };
