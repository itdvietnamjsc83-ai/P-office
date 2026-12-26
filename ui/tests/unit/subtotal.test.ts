// L2 (P2): Tổng phụ và phân cấp nhiều mức như Excel – SUBTOTAL bỏ tổng phụ lồng và hàng ẩn (101–111) / hàng lọc,
// lên kế hoạch chèn hàng tổng (dưới/trên dữ liệu, không thay tổng phụ cũ), nút mức 1-2-3, ghi/đọc XLSX (outlineLevel, collapsed, summaryBelow).
import { describe, expect, it } from 'vitest';
import { getValue, type Book } from '../../src/apps/formula';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { collapsedRows, fromLevels, groupAdd, groupRemove, maxLevel, showLevel, toLevels, withLevels } from '../../src/apps/sheet/outline';
import { fillSubtotals, outlineFromFormulas, planSubtotal, subtotalRows, type SubOpts } from '../../src/apps/sheet/subtotal';
import { shiftSheet } from '../../src/apps/sheet/shift';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';

const mkBook = (cells: Record<string, string>, hidden: (r: number) => number = () => 0): Book => ({
  names: ['S1'], raw: (_s, a) => cells[a] ?? '', formulas: () => Object.keys(cells).filter((a) => cells[a].startsWith('=')), rowHidden: (_s, r) => hidden(r),
});
const val = (b: Book, a: string) => { try { return getValue(b, 0, a); } catch (e) { return (e as Error).message; } };

describe('SUBTOTAL như Excel', () => {
  it('bỏ ô có SUBTOTAL khác trong vùng (tổng chung không cộng hai lần)', () => {
    const b = mkBook({ A1: '1', A2: '2', A3: '=SUBTOTAL(9,A1:A2)', A4: '10', A5: '=SUBTOTAL(9,A4:A4)', A6: '=SUBTOTAL(9,A1:A5)', B1: '=SUM(A1:A5)' });
    expect(val(b, 'A3')).toBe(3);
    expect(val(b, 'A6')).toBe(13);
    expect(val(b, 'B1')).toBe(26); // SUM vẫn cộng cả tổng phụ
  });
  it('101–111 bỏ hàng ẩn; 1–11 vẫn tính hàng ẩn; hàng bị lọc bị bỏ với mọi mã', () => {
    const b = mkBook({ A1: '1', A2: '2', A3: '4', B1: '=SUBTOTAL(9,A1:A3)', B2: '=SUBTOTAL(109,A1:A3)', B3: '=SUBTOTAL(103,A1:A3)' }, (r) => (r === 1 ? 1 : r === 2 ? 2 : 0));
    expect(val(b, 'B1')).toBe(3); // hàng 3 bị lọc → bỏ; hàng 2 ẩn → vẫn cộng
    expect(val(b, 'B2')).toBe(1);
    expect(val(b, 'B3')).toBe(1);
  });
});

describe('Phân cấp nhiều mức', () => {
  it('Nhóm lồng nhau, mức, Bỏ nhóm giảm một mức, nút mức', () => {
    let g = groupAdd(undefined, 1, 10);
    g = groupAdd(g, 2, 4);
    g = groupAdd(g, 6, 8);
    expect(maxLevel(g)).toBe(2);
    expect(withLevels(g).map((x) => [x.g.r0, x.g.r1, x.lvl])).toEqual([[1, 10, 1], [2, 4, 2], [6, 8, 2]]);
    expect(toLevels(g).get(3)).toBe(2);
    const l1 = showLevel(g, 1);
    expect(collapsedRows(l1).size).toBe(10);
    const l2 = showLevel(g, 2);
    expect([...collapsedRows(l2)].sort((a, b) => a - b)).toEqual([2, 3, 4, 6, 7, 8]);
    expect(collapsedRows(showLevel(g, 3)).size).toBe(0);
    const u = groupRemove(g, 6, 8)!;
    expect(withLevels(u).map((x) => [x.g.r0, x.g.r1, x.lvl])).toEqual([[1, 10, 1], [2, 4, 2]]);
    expect(groupRemove(g, 20, 22)).toBeNull();
  });
  it('fromLevels giữ trạng thái thu gọn của nhóm cũ cùng dải', () => {
    const g = groupAdd(groupAdd(undefined, 0, 5), 1, 2);
    g[1].collapsed = true;
    const lv = toLevels(g); lv.set(9, 1);
    const n = fromLevels(lv, g);
    expect(n.find((x) => x.r0 === 1)?.collapsed).toBe(true);
  });
});

/** danh sách: tiêu đề + 6 hàng, nhóm theo Miền */
const list = (): SheetData => {
  const rows = [['Miền', 'Tỉnh', 'Doanh thu'], ['Bắc', 'HN', '10'], ['Bắc', 'HP', '20'], ['Trung', 'Huế', '5'], ['Nam', 'HCM', '30'], ['Nam', 'CT', '7'], ['Nam', 'VT', '3']];
  const cells: SheetData['cells'] = {};
  rows.forEach((r, i) => r.forEach((v, c) => { cells[String.fromCharCode(65 + c) + (i + 1)] = { v }; }));
  return { name: 'S1', cells, setup: defaultSetup() };
};
const X = { r0: 0, c0: 0, r1: 6, c1: 2 };
const O: SubOpts = { by: 0, code: 9, cols: [2], replace: true, pageBreak: false, below: true };
/** chèn hàng theo kế hoạch rồi ghi hàng tổng (như Sheet.tsx nhưng không điều chỉnh công thức cả sổ) */
const run = (s: SheetData, o: SubOpts, x = X) => {
  const key = (sh: SheetData) => (r: number) => sh.cells[`A${r + 1}`]?.v ?? '';
  const plan = planSubtotal(s, x, o, key(s));
  for (const i of plan.inserts) shiftSheet(s, 'row', i.at, 1);
  fillSubtotals(s, x, o, plan);
  return plan;
};
const col = (s: SheetData, c: string, n: number) => Array.from({ length: n }, (_, k) => s.cells[`${c}${k + 1}`]?.v ?? '');

describe('Tổng phụ: kế hoạch chèn và phân cấp', () => {
  it('Tổng ở dưới dữ liệu: hàng tổng sau mỗi nhóm + Tổng cộng, phân cấp 3 mức', () => {
    const s = list();
    const plan = run(s, O);
    expect(plan.inserts.map((i) => i.at)).toEqual([3, 5, 9, 10]);
    expect(col(s, 'A', 11)).toEqual(['Miền', 'Bắc', 'Bắc', 'Tổng Bắc', 'Trung', 'Tổng Trung', 'Nam', 'Nam', 'Nam', 'Tổng Nam', 'Tổng cộng']);
    expect(col(s, 'C', 11).slice(3)).toEqual(['=SUBTOTAL(9,C2:C3)', '5', '=SUBTOTAL(9,C5:C5)', '30', '7', '3', '=SUBTOTAL(9,C7:C9)', '=SUBTOTAL(9,C2:C10)']);
    expect(s.cells.A4.s?.b && s.cells.C4.s?.b).toBe(true);
    expect(maxLevel(s.groups)).toBe(2); // nút 1, 2, 3
    expect(withLevels(s.groups).map((x) => [x.g.r0, x.g.r1, x.lvl])).toEqual([[1, 9, 1], [1, 2, 2], [4, 4, 2], [6, 8, 2]]);
    const b: Book = { names: ['S1'], raw: (_x, a) => s.cells[a]?.v ?? '' };
    expect(getValue(b, 0, 'C11')).toBe(75);
    expect(subtotalRows(s, { ...X, r1: 10 })).toEqual([3, 5, 9, 10]);
  });
  it('Tổng ở trên dữ liệu: Tổng cộng ngay dưới tiêu đề, hàng tổng trước mỗi nhóm, olAbove', () => {
    const s = list();
    run(s, { ...O, below: false });
    expect(col(s, 'A', 11)).toEqual(['Miền', 'Tổng cộng', 'Tổng Bắc', 'Bắc', 'Bắc', 'Tổng Trung', 'Trung', 'Tổng Nam', 'Nam', 'Nam', 'Nam']);
    expect(s.cells.C2.v).toBe('=SUBTOTAL(9,C3:C11)');
    expect(s.cells.C3.v).toBe('=SUBTOTAL(9,C4:C5)');
    expect(s.olAbove).toBe(true);
    expect(withLevels(s.groups).map((x) => [x.g.r0, x.g.r1, x.lvl])).toEqual([[2, 10, 1], [3, 4, 2], [6, 6, 2], [8, 10, 2]]);
  });
  it('Không thay tổng phụ cũ: Trung bình chèn trên Tổng của từng nhóm, Trung bình chung trên Tổng cộng', () => {
    const s = list();
    run(s, O);
    run(s, { ...O, code: 1, replace: false }, { ...X, r1: 10 });
    expect(col(s, 'A', 15)).toEqual(['Miền', 'Bắc', 'Bắc', 'Trung bình Bắc', 'Tổng Bắc', 'Trung', 'Trung bình Trung', 'Tổng Trung', 'Nam', 'Nam', 'Nam', 'Trung bình Nam', 'Tổng Nam', 'Trung bình chung', 'Tổng cộng']);
    expect(s.cells.C4.v).toBe('=SUBTOTAL(1,C2:C3)');
  });
  it('Ngắt trang giữa các nhóm: trang mới ở đầu mỗi nhóm sau', () => {
    const s = list();
    run(s, { ...O, pageBreak: true });
    expect(s.breaks?.rows).toEqual([4, 6]);
  });
  it('Tự động phân cấp từ công thức SUM liền kề', () => {
    const s = list();
    s.cells.C8 = { v: '=SUM(C5:C7)' };
    expect(outlineFromFormulas(s).map((g) => [g.r0, g.r1])).toEqual([[4, 6]]);
  });
});

describe('XLSX: phân cấp nhiều mức', () => {
  it('ghi outlineLevel 1–2, collapsed, hidden, summaryBelow và đọc lại đúng', async () => {
    const s = list();
    run(s, { ...O, below: false });
    s.groups![1].collapsed = true; // nhóm Bắc thu gọn
    const out = await writeXlsx([s], { names: ['S1'], active: 0 });
    const f = await readXlsx(out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer);
    const r = f.book[0];
    expect(r.olAbove).toBe(true);
    expect(withLevels(r.groups).map((x) => [x.g.r0, x.g.r1, x.lvl, !!x.g.collapsed])).toEqual([[2, 10, 1, false], [3, 4, 2, true], [6, 6, 2, false], [8, 10, 2, false]]);
    expect(r.rowH?.[3]).toBeUndefined(); // hàng ẩn do thu gọn không thành hàng bị Ẩn
  });
});
