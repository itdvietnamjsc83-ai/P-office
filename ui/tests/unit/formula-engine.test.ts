// Bộ tính công thức: phép toán mảng như Excel (SUMPRODUCT điều kiện), giao ngầm định, chuỗi phụ thuộc rất sâu
// (cộng dồn 20.000 hàng không tràn ngăn xếp) và bộ nhớ đệm theo phiên bản sổ.
import { describe, expect, it } from 'vitest';
import { getValue, type Book } from '../../src/apps/formula';

/** Sổ nhỏ từ bảng địa chỉ → nội dung ô, mỗi trang một bảng */
const mk = (sheets: Record<string, string>[], names = sheets.map((_, i) => `S${i + 1}`)): Book => ({
  names,
  raw: (s, a) => sheets[s]?.[a] ?? '',
  formulas: (s) => Object.keys(sheets[s] ?? {}).filter((a) => sheets[s][a].startsWith('=')),
});
const val = (b: Book, s: number, a: string) => { try { return getValue(b, s, a); } catch (e) { return (e as Error).message; } };

describe('bộ tính công thức', () => {
  it('phép toán trên vùng tính theo từng phần tử (SUMPRODUCT có điều kiện, SUM mảng)', () => {
    const d: Record<string, string> = {};
    const groups = ['N1', 'N2', 'N1', 'N3', 'N1'], qty = [3, 5, 7, 11, 13];
    groups.forEach((g, i) => { d[`A${i + 1}`] = g; d[`B${i + 1}`] = String(qty[i]); });
    Object.assign(d, {
      D1: '=SUMPRODUCT((A1:A5="N1")*B1:B5)',
      D2: '=SUMPRODUCT((A1:A5="N1")*(B1:B5>5))',
      D3: '=SUM(B1:B5*2)',
      D4: '=SUMPRODUCT(--(A1:A5<>"N1"))',
      D5: '=SUMPRODUCT(B1:B5,B1:B5)',
      D6: '=SUMPRODUCT((A1:A5="N9")*B1:B5)',
      D7: "=SUMPRODUCT(('S1'!A1:A5=\"N1\")*'S1'!B1:B5)",
      D8: '=SUM((B1:B5>4)*1)',
      D9: '=A1:A5',
    });
    const b = mk([d]);
    expect(val(b, 0, 'D1')).toBe(3 + 7 + 13);
    expect(val(b, 0, 'D2')).toBe(2);
    expect(val(b, 0, 'D3')).toBe(2 * (3 + 5 + 7 + 11 + 13));
    expect(val(b, 0, 'D4')).toBe(2);
    expect(val(b, 0, 'D5')).toBe(9 + 25 + 49 + 121 + 169);
    expect(val(b, 0, 'D6')).toBe(0);
    expect(val(b, 0, 'D7')).toBe(23);
    expect(val(b, 0, 'D8')).toBe(4);
    // vùng nhiều ô đứng một mình ở hàng ngoài vùng → #VALUE! (giao ngầm định không có phần tử)
    expect(val(b, 0, 'D9')).toBe('#VALUE!');
  });

  it('giao ngầm định: =B1:B5*10 ở hàng 3 lấy B3', () => {
    const b = mk([{ B1: '1', B2: '2', B3: '3', B4: '4', B5: '5', C3: '=B1:B5*10' }]);
    expect(val(b, 0, 'C3')).toBe(30);
  });

  it('lỗi trong một phần tử chỉ làm lỗi phần tử đó; SUMPRODUCT gặp lỗi thì báo lỗi', () => {
    const b = mk([{ A1: '1', A2: '=1/0', A3: '3', B1: '=SUMPRODUCT(A1:A3*1)', B2: '=IFERROR(SUMPRODUCT(A1:A3*1),-1)' }]);
    expect(val(b, 0, 'B1')).toBe('#DIV/0!');
    expect(val(b, 0, 'B2')).toBe(-1);
  });

  it('chuỗi cộng dồn 20.000 hàng không tràn ngăn xếp, tính đúng và nhanh', () => {
    const d: Record<string, string> = {};
    const N = 20000;
    for (let r = 1; r <= N; r++) { d[`A${r}`] = String(r); d[`B${r}`] = r === 1 ? '=A1' : `=B${r - 1}+A${r}`; }
    d.C1 = `=SUMIF(A1:A${N},">10000",A1:A${N})`;
    const b = mk([d]);
    const t = performance.now();
    expect(val(b, 0, `B${N}`)).toBe((N * (N + 1)) / 2);
    expect(val(b, 0, 'C1')).toBe((N * (N + 1)) / 2 - (10000 * 10001) / 2);
    expect(performance.now() - t).toBeLessThan(5000);
  });

  it('bộ nhớ đệm theo phiên bản sổ: sổ mới (dữ liệu đổi) tính lại', () => {
    const d = { A1: '5', B1: '=A1*2' };
    expect(val(mk([d]), 0, 'B1')).toBe(10);
    expect(val(mk([{ ...d, A1: '7' }]), 0, 'B1')).toBe(14);
  });
});

describe('tính lại từng phần sau khi sửa ô (carryMemo) và sao chép khi ghi (cowEdit)', () => {
  it('chỉ ô bị ảnh hưởng được tính lại; ô khác dùng kết quả cũ', async () => {
    const { carryMemo } = await import('../../src/apps/formula');
    const { cowEdit, diffCells } = await import('../../src/apps/sheet/cow');
    const { defaultSetup } = await import('../../src/apps/sheet/model');
    const cells: Record<string, { v: string }> = {};
    const N = 3000;
    for (let r = 1; r <= N; r++) { cells[`A${r}`] = { v: String(r) }; cells[`B${r}`] = { v: r === 1 ? '=A1' : `=B${r - 1}+A${r}` }; }
    cells.C1 = { v: `=SUM(A1:A${N})` }; cells.D1 = { v: '=SUMPRODUCT((A1:A10>5)*A1:A10)' }; cells.E1 = { v: '=Z9*2' }; cells.F1 = { v: "=S2!A1+1" };
    let book = [{ name: 'S1', cells, setup: defaultSetup() }, { name: 'S2', cells: { A1: { v: '100' } }, setup: defaultSetup() }] as unknown as import('../../src/apps/sheet/model').SheetData[];
    const apiOf = (b: typeof book): Book => ({ names: b.map((s) => s.name), raw: (s, a) => b[s]?.cells[a]?.v ?? '', formulas: (s) => Object.keys(b[s].cells).filter((a) => b[s].cells[a].v.startsWith('=')) });
    let api = apiOf(book);
    const all = () => ['B' + N, 'C1', 'D1', 'E1', 'F1'].map((a) => val(api, 0, a));
    expect(all()).toEqual([(N * (N + 1)) / 2, (N * (N + 1)) / 2, 6 + 7 + 8 + 9 + 10, 0, 101]);
    const edit = (f: (b: typeof book) => void) => {
      const old = book, oldApi = api, snap = JSON.stringify(old);
      book = cowEdit(book, (b) => { f(b); return b; });
      expect(JSON.stringify(old)).toBe(snap); // bản cũ không bị sửa tại chỗ (Hoàn tác)
      api = apiOf(book);
      const ch: string[] = []; book.forEach((s, i) => { if (s !== old[i] && s.cells !== old[i].cells) diffCells(old[i].cells, s.cells, i, ch); });
      carryMemo(oldApi, api, ch);
      return ch;
    };
    // sửa A5: 5 → 1005 (chuỗi B, tổng C, mảng D đều đổi)
    expect(edit((b) => { b[0].cells.A5 = { ...b[0].cells.A5, v: '1005' }; })).toEqual(['0!A5']);
    expect(all()).toEqual([(N * (N + 1)) / 2 + 1000, (N * (N + 1)) / 2 + 1000, 1005 + 6 + 7 + 8 + 9 + 10, 0, 101]);
    // sửa A7 (trong vùng mảng của D1)
    edit((b) => { b[0].cells.A7.v = '0'; });
    expect(val(api, 0, 'D1')).toBe(1005 + 6 + 8 + 9 + 10);
    // ô trống mới mà E1 tham chiếu; trang khác
    edit((b) => { b[0].cells.Z9 = { v: '21' }; b[1].cells.A1.v = '200'; });
    expect([val(api, 0, 'E1'), val(api, 0, 'F1')]).toEqual([42, 201]);
    // đổi công thức của chính ô
    edit((b) => { b[0].cells.C1.v = '=A1+A2'; });
    expect(val(api, 0, 'C1')).toBe(3);
    // xóa ô
    edit((b) => { delete b[0].cells.Z9; });
    expect(val(api, 0, 'E1')).toBe(0);
  });
});

describe('nhập công thức như Excel', () => {
  it('kết quả mang định dạng ngày của ô tham chiếu; tên hàm, tham chiếu viết hoa', async () => {
    const { inheritFmt, normalizeFormula } = await import('../../src/apps/formula');
    const cells: Record<string, string> = { I9: '14/10/2026', I10: '65', J1: '0,5', K1: '=TODAY()' };
    const fmts: Record<string, string> = { J1: 'percent', L1: 'currency' };
    const b = mk([cells]);
    const fo = (_s: number, a: string) => fmts[a];
    expect(inheritFmt(b, 0, '=I9+I10', fo)).toBe('date');
    expect(inheritFmt(b, 0, '=I10+I9', fo)).toBe('date');
    expect(inheritFmt(b, 0, '=J1*2', fo)).toBe('percent');
    expect(inheritFmt(b, 0, '=K1+30', fo)).toBe('date');
    expect(inheritFmt(b, 0, '=L1*3', fo)).toBe('currency');
    expect(inheritFmt(b, 0, '=YEAR(I9)', fo)).toBeUndefined();
    expect(inheritFmt(b, 0, '=COUNT(I9:I10)', fo)).toBeUndefined();
    expect(inheritFmt(b, 0, '=I10*2', fo)).toBeUndefined();
    expect(inheritFmt(b, 0, '="I9"&I10', fo)).toBeUndefined();
    expect(normalizeFormula('=i9+i10')).toBe('=I9+I10');
    expect(normalizeFormula("=sum(a1:$b$3)+'tháng 1'!c2&\"abc a1\"")).toBe("=SUM(A1:$B$3)+'tháng 1'!C2&\"abc a1\"");
    expect(normalizeFormula('=vlookup(a2,data,2,false)')).toBe('=VLOOKUP(A2,data,2,false)');
    expect(normalizeFormula('ab12')).toBe('ab12');
  });
});

describe('chỉ mục tra cứu giữ đúng ngữ nghĩa so khớp', () => {
  it('VLOOKUP/MATCH/SUMIF/COUNTIF trên vùng lớn cho kết quả như dò tuần tự', () => {
    const d: Record<string, string> = {};
    const N = 300;
    for (let r = 1; r <= N; r++) {
      d[`A${r}`] = r % 7 === 0 ? `Mã${r}` : r % 11 === 0 ? `0${r}` : String(r);
      d[`B${r}`] = String(r * 10);
      d[`C${r}`] = r % 3 === 0 ? 'nhóm A' : r % 3 === 1 ? 'Nhóm B' : 'TRUE';
    }
    const f: Record<string, string> = {
      E1: `=VLOOKUP(5,A1:B${N},2,FALSE)`, E2: `=VLOOKUP("mã14",A1:B${N},2,FALSE)`, E3: `=VLOOKUP("22",A1:B${N},2,FALSE)`,
      E4: `=VLOOKUP("022",A1:B${N},2,FALSE)`, E5: `=VLOOKUP(22,A1:B${N},2,FALSE)`, E6: `=MATCH("NHÓM A",C1:C${N},0)`,
      E7: `=COUNTIF(C1:C${N},"nhóm a")`, E8: `=SUMIF(C1:C${N},"Nhóm B",B1:B${N})`, E9: `=COUNTIF(A1:A${N},5)`,
      E10: `=COUNTIF(A1:A${N},"22")`, E11: `=COUNTIFS(C1:C${N},"nhóm a",B1:B${N},">1000")`, E12: `=COUNTIF(C1:C${N},TRUE)`,
      E13: `=COUNTIF(C1:C${N},"true")`, E14: `=XLOOKUP("Mã21",A1:A${N},B1:B${N})`, E15: `=VLOOKUP("Mã*",A1:B${N},2,FALSE)`,
      E16: `=VLOOKUP(9999,A1:B${N},2,FALSE)`,
    };
    const b = mk([{ ...d, ...f }]);
    // tính lại bằng cách dò tuần tự (vùng nhỏ hơn ngưỡng chỉ mục) để so sánh: chia vùng 300 hàng thành các vùng < 64
    const counted = (pred: (r: number) => boolean) => Array.from({ length: N }, (_, i) => i + 1).filter(pred);
    expect(val(b, 0, 'E1')).toBe(50);
    expect(val(b, 0, 'E2')).toBe(140);
    expect(val(b, 0, 'E3')).toBe(220); // A22 nhập "022" là số 22 → "22" khớp như Excel
    expect(val(b, 0, 'E4')).toBe(220);
    expect(val(b, 0, 'E5')).toBe(220); // số 22 khớp chữ dạng số "022"
    expect(val(b, 0, 'E6')).toBe(3);
    expect(val(b, 0, 'E7')).toBe(counted((r) => r % 3 === 0).length);
    expect(val(b, 0, 'E8')).toBe(counted((r) => r % 3 === 1).reduce((x, r) => x + r * 10, 0));
    expect(val(b, 0, 'E9')).toBe(1);
    expect(val(b, 0, 'E10')).toBe(1);
    expect(val(b, 0, 'E11')).toBe(counted((r) => r % 3 === 0 && r * 10 > 1000).length);
    expect(val(b, 0, 'E12')).toBe(counted((r) => r % 3 === 2).length); // nhập TRUE là giá trị logic
    expect(val(b, 0, 'E13')).toBe(counted((r) => r % 3 === 2).length);
    expect(val(b, 0, 'E14')).toBe(210);
    expect(val(b, 0, 'E15')).toBe(70);
    expect(val(b, 0, 'E16')).toBe('#N/A');
  });
});

describe('chỉ mục điều kiện = dò tuần tự (so chéo)', () => {
  it('COUNTIF/SUMIF trên vùng 300 hàng bằng tổng các vùng con < 64 hàng', () => {
    const d: Record<string, string> = {};
    const vals = ['5', '05', '5.0', 'abc', 'ABC', 'Ábc', 'TRUE', 'true', "'5", '01/02/2026', '46054', '', 'x y', ' 5 ', 'FALSE', '0', '-0', '1e1', '10'];
    const N = 300;
    for (let r = 1; r <= N; r++) { d[`A${r}`] = vals[r % vals.length]; d[`B${r}`] = String(r); }
    const crits = ['5', '"5"', '"05"', '"abc"', '"ábc"', 'TRUE', '"true"', '"01/02/2026"', '46054', '"x y"', '"5.0"', '0', '"0"', '10', '"1e1"', 'FALSE', '"false"'];
    const f: Record<string, string> = {};
    crits.forEach((c, i) => {
      f[`D${i + 1}`] = `=COUNTIF(A1:A${N},${c})`;
      f[`E${i + 1}`] = Array.from({ length: 5 }, (_, k) => `COUNTIF(A${k * 60 + 1}:A${k * 60 + 60},${c})`).join('+').replace(/^/, '=');
      f[`F${i + 1}`] = `=SUMIF(A1:A${N},${c},B1:B${N})`;
      f[`G${i + 1}`] = Array.from({ length: 5 }, (_, k) => `SUMIF(A${k * 60 + 1}:A${k * 60 + 60},${c},B${k * 60 + 1}:B${k * 60 + 60})`).join('+').replace(/^/, '=');
    });
    const b = mk([{ ...d, ...f }]);
    crits.forEach((c, i) => {
      expect([c, val(b, 0, `D${i + 1}`)]).toEqual([c, val(b, 0, `E${i + 1}`)]);
      expect([c, val(b, 0, `F${i + 1}`)]).toEqual([c, val(b, 0, `G${i + 1}`)]);
    });
  });
});

describe('tham chiếu cả cột A:D và cả hàng 1:5 như Excel', () => {
  it('tính đúng, chỉ duyệt tới ô cuối có dữ liệu, tính lại khi nhập thêm hàng dưới cùng', async () => {
    const { carryMemo, shiftFormula } = await import('../../src/apps/formula');
    const { cellsExtent } = await import('../../src/apps/sheet/model');
    const mkCells = (o: Record<string, string>) => Object.fromEntries(Object.entries(o).map(([k, v]) => [k, { v }]));
    let dm = mkCells({ A1: 'Mã', B1: 'Tên', D1: 'Giá', A2: 'SP1', B2: 'Bút', D2: '1000', A3: 'SP2', B3: 'Vở', D3: '2500' });
    let gd = mkCells({
      A1: 'Mã', B1: 'SL', A2: 'SP2', B2: '3', A3: 'SP1', B3: '4',
      C2: "=VLOOKUP(A2,'Danh mục'!$A:$D,4,FALSE)", C3: "=VLOOKUP(A3,'Danh mục'!A:D,2,FALSE)",
      E1: '=SUM(B:B)', E2: '=COUNTA(A:A)', E3: '=SUMIF(A:A,"SP1",B:B)', E4: '=SUM(2:3)', E5: "=MAX('Danh mục'!$D:$D)",
      E6: '=SUM($B$2:$B$3)', E7: '=SUMPRODUCT(--(A:A="SP2"),B:B)', E8: '=SUBTOTAL(9,B:B)', E9: '=COUNTIF(1:1,"Mã")',
    });
    const apiOf = (): Book => {
      const sh = [dm, gd] as Record<string, { v: string }>[];
      return { names: ['Danh mục', 'Giao dịch'], raw: (s, a) => sh[s]?.[a]?.v ?? '', extent: (s) => cellsExtent(sh[s] as never).val, formulas: (s) => Object.keys(sh[s]).filter((a) => sh[s][a].v.startsWith('=')) };
    };
    let api = apiOf();
    const t0 = performance.now();
    expect(['C2', 'C3', 'E1', 'E2', 'E3', 'E4', 'E5', 'E6', 'E7', 'E8', 'E9'].map((a) => val(api, 1, a))).toEqual([2500, 'Bút', 7, 3, 4, 3 + 2500 + 3 + 4 + 4, 2500, 7, 3, 7, 1]);
    expect(performance.now() - t0).toBeLessThan(500);
    // nhập thêm hàng 4 (dưới ô cuối cũ): các công thức cả cột tính lại
    const old = api;
    gd = { ...gd, A4: { v: 'SP2' }, B4: { v: '10' } };
    api = apiOf();
    carryMemo(old, api, ['1!A4', '1!B4']);
    expect(['E1', 'E2', 'E3', 'E7', 'E8'].map((a) => val(api, 1, a))).toEqual([17, 4, 4, 13, 17]);
    // sửa bảng tra ở trang khác: VLOOKUP cả cột tính lại
    const old2 = api;
    dm = { ...dm, D3: { v: '3000' } };
    api = apiOf();
    carryMemo(old2, api, ['0!D3']);
    expect([val(api, 1, 'C2'), val(api, 1, 'E5')]).toEqual([3000, 3000]);
    // điền sang phải/xuống dưới: phần tương đối dời, phần có $ giữ nguyên
    expect(shiftFormula('=SUM(B:B)+VLOOKUP(A2,$A:$D,2,0)', 1, 1)).toBe('=SUM(C:C)+VLOOKUP(B3,$A:$D,2,0)');
    expect(shiftFormula('=SUM(2:3)+SUM($1:$1)', 2, 0)).toBe('=SUM(4:5)+SUM($1:$1)');
  });

  it('hàm một giá trị nhận vùng: tính từng phần tử trong hàm mảng, lấy ô cùng hàng khi đứng riêng', () => {
    const d: Record<string, string> = {};
    ['15/01/2026', '03/02/2026', '20/01/2026', '', '09/02/2026'].forEach((x, i) => { if (x) d[`A${i + 1}`] = x; d[`B${i + 1}`] = String((i + 1) * 10); d[`C${i + 1}`] = ['ab', 'abc', '', 'x1', 'ab'][i]; });
    const F: [string, unknown][] = [
      ['SUMPRODUCT((MONTH(A1:A5)=2)*B1:B5)', 70], ['SUMPRODUCT((YEAR(A1:A5)=2026)*1)', 4], ['SUMPRODUCT(LEN(C1:C5))', 9], ['SUM(ROUND(B1:B5/3,0))', 50],
      ['SUMPRODUCT(--ISNUMBER(SEARCH("ab",C1:C5)))', 3], ['MAX(IF(B1:B5<40,B1:B5))', 30], ['SUM(IFERROR(B1:B5/(B1:B5-20),0))', -10 / 10 + 30 / 10 + 40 / 20 + 50 / 30], ['SUMPRODUCT(1/COUNTIF(C1:C3,C1:C3&""))', 3],
      ['SUM(COUNTIF(C1:C5,{"ab","x1"}))', 3], ['SUM(LARGE(B1:B5,{1,2,3}))', 120], ['SUM(INDEX(A1:C5,0,2))', 150], ['SUMPRODUCT(ROW(1:10))', 55], ['SUM(ROW(INDIRECT("1:"&4)))', 10],
      ['VLOOKUP("x1",CHOOSE({1,2},C1:C5,B1:B5),2,FALSE)', 40], ['VLOOKUP("abc",IF({1,0},C1:C5,B1:B5),2,FALSE)', 20], ['INDEX(B1:B5,SMALL(IF(C1:C5="ab",ROW(C1:C5)),2))', 50], ['SUM({1,2;3,4})', 10], ['IF(1,B2:B2,0)', 20],
      ['SUM(IF(TRUE,B1:B5))', 150], ['SUMPRODUCT(SUMIF(C1:C5,{"ab";"abc"},B1:B5))', 80], ['INDEX(B1:B5,MATCH(1,(C1:C5="ab")*(B1:B5>10),0))', 50],
    ];
    F.forEach(([f], i) => { d[`H${i + 20}`] = '=' + f; });
    d.F2 = '=MONTH(A1:A5)'; d.F3 = '=IF(B1:B5>20,"lớn","nhỏ")'; d.F1 = '=IF(B1:B5>20,"lớn","nhỏ")'; d.F9 = '=LEN(B1:B5)'; d.G2 = '=VLOOKUP(C1:C5,C1:C5,1,0)';
    const b = mk([d]);
    F.forEach(([f, v], i) => { const x = val(b, 0, `H${i + 20}`); if (typeof v === 'number') expect(x, f).toBeCloseTo(v, 9); else expect(x, f).toBe(v); });
    expect([val(b, 0, 'F2'), val(b, 0, 'F3'), val(b, 0, 'F1'), val(b, 0, 'G2')]).toEqual([2, 'lớn', 'nhỏ', 'abc']);
  });
});
