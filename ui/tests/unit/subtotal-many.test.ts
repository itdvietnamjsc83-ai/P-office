// S58: Tổng phụ trên cột có hàng nghìn giá trị khác nhau từng treo phần mềm (chèn từng hàng, mỗi hàng dò lại cả sổ).
// rowSteps gộp các hàng xóa/chèn thành một lượt; kết quả phải y như làm từng hàng.
import { describe, expect, it } from 'vitest';
import { insMap, shiftSpan } from '../../src/apps/formula';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { withLevels } from '../../src/apps/sheet/outline';
import { rowSteps, shiftBookRefs, shiftDefs, shiftSheet } from '../../src/apps/sheet/shift';
import { fillSubtotals, planSubtotal, subtotalRows, type SubOpts } from '../../src/apps/sheet/subtotal';

type Op = { axis: 'row' | 'col'; at: number; delta: number; del?: number[]; ins?: number[] };
const run = (b: SheetData[], defs: Record<string, string>, ops: Op[]) => {
  let d = defs;
  for (const op of ops) { d = shiftDefs(d, b[0].name, op); shiftBookRefs(b, b, 0, op); shiftSheet(b[0], 'row', op.at, op.delta, op.del, op.ins); }
  return { b, d };
};
const mk = (): SheetData[] => {
  const cells: SheetData['cells'] = {};
  for (let r = 1; r <= 40; r++) {
    cells[`A${r}`] = { v: `K${r}`, s: { b: r % 3 === 0, bg: r % 2 ? '#FFEE00' : undefined } };
    cells[`B${r}`] = r % 7 === 0 ? { v: `=SUM(B1:B${r - 1})+$C$${r}` } : { v: String(r), s: r % 5 === 0 ? { fmt: 'checkbox' } : undefined };
    if (r % 4 === 0) cells[`D${r}`] = { v: `=A${r + 1}&"A5"&Khac!B${r}`, s: { i: true } };
  }
  const S = { name: 'Dữ liệu', cells, setup: { ...defaultSetup, printArea: 'A1:D30', titleRows: '$3:$4' }, rowH: { 4: 30, 9: 0, 12: 44, 20: 25 }, breaks: { rows: [6, 15], cols: [2] },
    merges: [{ r0: 5, c0: 5, r1: 8, c1: 6 }, { r0: 21, c0: 5, r1: 22, c1: 5 }], groups: [{ r0: 3, r1: 12 }, { r0: 5, r1: 7 }], valid: [{ r0: 2, c0: 0, r1: 18, c1: 0, type: 'list', f1: 'A3:A9' }],
    filter: { r0: 0, c0: 0, r1: 30, c1: 3 } } as unknown as SheetData;
  const K = { name: 'Khac', cells: { A1: { v: "=SUM('Dữ liệu'!B2:B20)" }, A2: { v: "='Dữ liệu'!A14" }, B4: { v: '7' } }, setup: { ...defaultSetup } } as unknown as SheetData;
  return [S, K];
};

describe('Tổng phụ với rất nhiều nhóm', () => {
  it('xóa và chèn nhiều hàng một lượt giống hệt làm từng hàng', () => {
    let seed = 7; const rnd = (n: number) => (seed = (seed * 1103515245 + 12345) % 2147483648) % n;
    for (let t = 0; t < 60; t++) {
      const pick = (n: number, max: number, min: number) => [...new Set(Array.from({ length: n }, () => min + rnd(max - min)))].sort((a, b) => a - b);
      const del = t % 3 ? pick(rnd(9), 40, 0) : [], ins = pick(1 + rnd(14), 45, 1);
      const defs = { Vung: "'Dữ liệu'!$A$2:$B$25", Khac: 'Khac!$A$1' };
      const one = run(mk(), defs, [...del.slice().reverse().map((at) => ({ axis: 'row' as const, at, delta: -1 })), ...ins.map((at) => ({ axis: 'row' as const, at, delta: 1 }))]);
      const all = run(mk(), defs, rowSteps(mk()[0], del, ins));
      expect(all, `lượt ${t}: xóa ${del} chèn ${ins}`).toEqual(one);
    }
  });
  it('insMap/shiftSpan với danh sách hàng chèn', () => {
    expect([0, 1, 2, 3].map((x) => insMap([1, 3, 4], x))).toEqual([0, 2, 5, 6]);
    expect(shiftSpan(1, 2, 0, 0, 100, undefined, [1, 3, 4])).toEqual([2, 5]);
  });
  it('mức nhóm đúng khi nhóm lồng, trùng và cắt chéo nhau', () => {
    const gs = [{ r0: 1, r1: 20 }, { r0: 1, r1: 20 }, { r0: 5, r1: 9 }, { r0: 8, r1: 12 }, { r0: 2, r1: 4 }, { r0: 9, r1: 9 }, { r0: 30, r1: 31 }];
    const slow = gs.map((g, i) => 1 + gs.filter((o, j) => j !== i && o.r0 <= g.r0 && o.r1 >= g.r1 && (o.r0 < g.r0 || o.r1 > g.r1 || j < i)).length);
    expect(withLevels(gs).map((x) => x.lvl)).toEqual(slow);
  });
  it('20.000 nhóm xong trong vài giây, công thức và nhóm đúng, chạy lại (Thay tổng phụ cũ) không đổi', () => {
    const N = 20000, cells: SheetData['cells'] = { A1: { v: 'Mã' }, B1: { v: 'Tiền' } };
    for (let r = 2; r <= N + 1; r++) { cells[`A${r}`] = { v: `K${r}` }; cells[`B${r}`] = { v: String(r) }; }
    const S = { name: 'S', cells, setup: { ...defaultSetup } } as unknown as SheetData;
    const o: SubOpts = { by: 0, code: 9, cols: [1], replace: true, pageBreak: false, below: true }, x = { r0: 0, c0: 0, r1: N, c1: 1 };
    const t0 = Date.now();
    const plan = planSubtotal(S, x, o, (r) => S.cells[`A${r + 1}`].v);
    run([S], {}, rowSteps(S, [], plan.inserts.map((i) => i.at)));
    fillSubtotals(S, x, o, plan);
    expect(withLevels(S.groups).length).toBe(N + 1);
    expect(Date.now() - t0).toBeLessThan(8000);
    expect([S.cells.B2.v, S.cells.B3.v, S.cells.A5.v, S.cells.B5.v]).toEqual(['2', '=SUBTOTAL(9,B2:B2)', 'Tổng K3', '=SUBTOTAL(9,B4:B4)']);
    expect(S.cells[`B${2 * N + 2}`].v).toBe(`=SUBTOTAL(9,B2:B${2 * N + 1})`);
    const rows = subtotalRows(S, { ...x, r1: plan.r1 });
    expect(rows.length).toBe(N + 1);
    run([S], {}, rowSteps(S, rows, []));
    expect(S.cells[`B${N + 1}`].v).toBe(String(N + 1));
  }, 30000);
});
