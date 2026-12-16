import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { cfAt, cfClearRect, cfContext, cfPaste, cfSlice, parseSqref, prepareCf, sqrefText } from '../../src/apps/sheet/cf';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { addr, getValue, type Book } from '../../src/apps/formula';
import { defaultSetup, type CF, type SheetData } from '../../src/apps/sheet/model';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const bookApi = (book: SheetData[]): Book => ({ names: book.map((s) => s.name), raw: (i, a) => book[i]?.cells[a]?.v ?? '', defs: {}, cached: (i, a) => book[i]?.cells[a]?.cv });

/** trang tính mẫu: A1:A10 = 10..100, B1:B10 chữ, C1 = 50 (ngưỡng) */
function sample(): SheetData {
  const s: SheetData = { name: 'Thử', cells: {}, setup: defaultSetup() };
  for (let r = 0; r < 10; r++) { s.cells[addr(r, 0)] = { v: String((r + 1) * 10) }; s.cells[addr(r, 1)] = { v: ['táo', 'cam', 'táo', 'xoài', 'Táo', 'chuối', 'cam', 'dưa', 'mít', 'na'][r] }; }
  s.cells.C1 = { v: '50' };
  s.cells.D1 = { v: '=1/0' };
  return s;
}
const A = (rule: Partial<CF> & { type: CF['type'] }): CF => ({ r0: 0, c0: 0, r1: 9, c1: 0, ...rule } as CF);
const run = (s: SheetData, rules: CF[]) => { const ctx = cfContext(bookApi([s]), 0, s.cells); const prep = prepareCf(rules, ctx); return (a: string) => { const m = /^([A-Z]+)(\d+)$/.exec(a)!; return cfAt(prep, +m[2] - 1, m[1].charCodeAt(0) - 65, ctx); }; };

describe('Định dạng có điều kiện – đánh giá như Excel', () => {
  it('so sánh giá trị, nằm giữa, toán hạng là ô', () => {
    const s = sample();
    const at = run(s, [A({ type: 'gt', a: '=$C$1', fmt: { fill: '#FFC7CE' } })]);
    expect(at('A5')).toBeNull(); expect(at('A6')?.fill).toBe('#FFC7CE');
    const bt = run(s, [A({ type: 'between', a: '30', b: '50', fmt: { color: '#006100' } })]);
    expect([bt('A2'), bt('A3'), bt('A5'), bt('A6')].map((x) => x?.color ?? null)).toEqual([null, '#006100', '#006100', null]);
    const nb = run(s, [A({ type: 'notBetween', a: '30', b: '50', fmt: { b: true } })]);
    expect(nb('A2')?.b).toBe(true); expect(nb('A4')).toBeNull();
  });
  it('văn bản có chứa / bắt đầu bằng (không phân biệt hoa thường), trùng lặp, duy nhất', () => {
    const s = sample();
    const B = (rule: Partial<CF> & { type: CF['type'] }) => ({ ...A(rule), c0: 1, c1: 1 } as CF);
    const tx = run(s, [B({ type: 'text', text: 'TÁO', textOp: 'contains', fmt: { fill: '#FFEB9C' } })]);
    expect(['B1', 'B2', 'B5'].map((a) => tx(a)?.fill ?? null)).toEqual(['#FFEB9C', null, '#FFEB9C']);
    const bg = run(s, [B({ type: 'text', text: 'c', textOp: 'begins', fmt: { b: true } })]);
    expect(bg('B2')?.b).toBe(true); expect(bg('B6')?.b).toBe(true); expect(bg('B1')).toBeNull();
    const du = run(s, [B({ type: 'dup', fmt: { fill: '#FFC7CE' } })]);
    expect(['B1', 'B2', 'B4', 'B5'].map((a) => !!du(a))).toEqual([true, true, false, true]);
    const un = run(s, [B({ type: 'uniq', fmt: { fill: '#C6EFCE' } })]);
    expect(['B1', 'B4'].map((a) => !!un(a))).toEqual([false, true]);
  });
  it('10 mục đầu/cuối, phần trăm, trên/dưới trung bình', () => {
    const s = sample();
    const top = run(s, [A({ type: 'top', rank: 3, fmt: { b: true } })]);
    expect(['A7', 'A8', 'A10'].map((a) => !!top(a))).toEqual([false, true, true]);
    const pct = run(s, [A({ type: 'bottom', rank: 20, pct: true, fmt: { b: true } })]);
    expect(['A1', 'A2', 'A3'].map((a) => !!pct(a))).toEqual([true, true, false]);
    const ab = run(s, [A({ type: 'above', fmt: { b: true } })]);
    expect(['A5', 'A6'].map((a) => !!ab(a))).toEqual([false, true]); // trung bình 55
    const be = run(s, [A({ type: 'below', eqAvg: true, fmt: { b: true } })]);
    expect(['A5', 'A6'].map((a) => !!be(a))).toEqual([true, false]);
  });
  it('công thức tương đối dời theo từng ô; ô lỗi / ô trống', () => {
    const s = sample();
    const ex = run(s, [A({ type: 'expr', formula: 'MOD(A1,20)=0', fmt: { fill: '#DDEBF7' } })]);
    expect(['A1', 'A2', 'A4'].map((a) => !!ex(a))).toEqual([false, true, true]);
    const rowRule = run(s, [{ r0: 0, c0: 0, r1: 9, c1: 1, type: 'expr', formula: '$A1>80', fmt: { b: true } }]);
    expect(!!rowRule('B9')).toBe(true); expect(!!rowRule('B8')).toBe(false); // cả hàng theo cột A
    const er = run(s, [{ r0: 0, c0: 3, r1: 1, c1: 3, type: 'err', fmt: { color: '#FF0000' } }]);
    expect(er('D1')?.color).toBe('#FF0000'); expect(er('D2')).toBeNull();
    const bl = run(s, [{ r0: 0, c0: 3, r1: 1, c1: 3, type: 'blank', fmt: { fill: '#EEEEEE' } }]);
    expect(bl('D2')?.fill).toBe('#EEEEEE');
  });
  it('thang màu, thanh dữ liệu, bộ biểu tượng (mốc mặc định và tùy chỉnh)', () => {
    const s = sample();
    const sc = run(s, [A({ type: 'scale', colors: ['#F8696B', '#FFEB84', '#63BE7B'] })]);
    expect(sc('A1')?.fill?.toUpperCase()).toBe('#F8696B'); expect(sc('A10')?.fill?.toUpperCase()).toBe('#63BE7B');
    const sc2 = run(s, [A({ type: 'scale', colors: ['#FFFFFF', '#000000'], vo: [{ t: 'num', v: '50' }, { t: 'num', v: '70' }] })]);
    expect(sc2('A2')?.fill?.toUpperCase()).toBe('#FFFFFF'); expect(sc2('A6')?.fill).toBe('#808080'); expect(sc2('A9')?.fill?.toUpperCase()).toBe('#000000');
    const bar = run(s, [A({ type: 'bar', barColor: '#638EC6', showValue: false })]);
    expect(bar('A1')?.bar?.pct).toBe(10); expect(bar('A10')?.bar?.pct).toBe(90); expect(bar('A1')?.hideValue).toBe(true);
    const ic = run(s, [A({ type: 'icons', iconSet: '3Arrows' })]);
    const icon = (a: string) => ic(a)?.icon;
    expect(icon('A1')).not.toBe(icon('A10')); expect(icon('A1')).toBe(icon('A3'));
    const icn = run(s, [A({ type: 'icons', iconSet: '3Flags', vo: [{ t: 'num', v: '0' }, { t: 'num', v: '40' }, { t: 'num', v: '90', gt: true }] })]);
    expect(icn('A9')?.icon).toBe(icn('A4')?.icon); // 90 không > 90 → nhóm giữa
    expect(icn('A10')?.icon).not.toBe(icn('A9')?.icon);
  });
  it('thứ tự ưu tiên và Dừng nếu đúng', () => {
    const s = sample();
    const both = run(s, [A({ type: 'gt', a: '80', fmt: { fill: '#FF0000' } }), A({ type: 'gt', a: '50', fmt: { fill: '#00FF00', b: true } })]);
    expect(both('A9')).toMatchObject({ fill: '#FF0000', b: true }); // quy tắc trên thắng thuộc tính trùng, thuộc tính khác vẫn cộng dồn
    const stop = run(s, [A({ type: 'gt', a: '80', fmt: { fill: '#FF0000' }, stop: true }), A({ type: 'gt', a: '50', fmt: { b: true } })]);
    expect(stop('A9')?.b).toBeUndefined(); expect(stop('A7')?.b).toBe(true);
  });
  it('vùng áp dụng: chữ ⇄ vùng, xóa quy tắc khỏi ô đã chọn tách vùng', () => {
    expect(parseSqref('=$A$1:$B$5,$D:$D;3:3')).toEqual([{ r0: 0, c0: 0, r1: 4, c1: 1 }, { r0: 0, r1: 1048575, c0: 3, c1: 3 }, { r0: 2, r1: 2, c0: 0, c1: 16383 }]);
    expect(parseSqref('=A1:B2:C3')).toBeNull(); expect(parseSqref('=XYZ')).toBeNull();
    expect(sqrefText({ r0: 0, c0: 0, r1: 4, c1: 1, type: 'gt', more: [{ r0: 0, r1: 1048575, c0: 3, c1: 3 }] })).toBe('=$A$1:$B$5,$D:$D');
    const left = cfClearRect([A({ type: 'gt', a: '1' })], { r0: 3, r1: 4, c0: 0, c1: 0 });
    expect(left).toHaveLength(1);
    expect(sqrefText(left[0])).toBe('=$A$1:$A$3,$A$6:$A$10');
    expect(cfClearRect([A({ type: 'gt', a: '1' })], { r0: 0, r1: 20, c0: 0, c1: 3 })).toEqual([]);
  });
  it('sao chép/dán mang theo quy tắc: cắt theo vùng nguồn, dời công thức tương đối, lặp theo khuôn, thay quy tắc cũ ở đích', () => {
    const rules = [A({ type: 'expr', formula: 'MOD(A1,20)=0', fmt: { b: true } }), A({ type: 'gt', a: '=$C$1', b: undefined, fmt: { i: true } })];
    const sl = cfSlice(rules, { r0: 2, r1: 5, c0: 0, c1: 0 });
    expect(sl.map(sqrefText)).toEqual(['=$A$3:$A$6', '=$A$3:$A$6']);
    expect(sl[0].formula).toBe('MOD(A3,20)=0'); expect(sl[1].a).toBe('=$C$1');
    const old: CF[] = [{ r0: 0, r1: 9, c0: 2, c1: 2, type: 'dup', fmt: { fill: '#FF0000' } }];
    const out = cfPaste(old, sl, { r0: 2, r1: 5, c0: 0, c1: 0 }, { r0: 0, r1: 7, c0: 2, c1: 2 });
    expect(out.map(sqrefText)).toEqual(['=$C$1:$C$4,$C$5:$C$8', '=$C$1:$C$4,$C$5:$C$8', '=$C$9:$C$10']);
    expect(out[0].formula).toBe('MOD(C1,20)=0'); expect(out[1].a).toBe('=$C$1');
    // công thức dời đúng ở ô thứ hai của khuôn lặp: C6 ↔ nguồn A4 (40 → đúng)
    const s = sample(); s.cells.C6 = { v: '40' }; s.cells.C2 = { v: '30' };
    const at = run(s, [out[0]]);
    expect(!!at('C6')).toBe(true); expect(!!at('C2')).toBe(false);
  });
});

describe('Định dạng có điều kiện – đọc/ghi XLSX', () => {
  it('ghi rồi đọc lại đủ loại quy tắc, định dạng dxf và mốc tùy chỉnh; openpyxl đọc được', async () => {
    const s = sample();
    const rules: CF[] = [
      A({ type: 'gt', a: '=$C$1', fmt: { fill: '#FFC7CE', color: '#9C0006' }, stop: true }),
      A({ type: 'between', a: '20', b: '40', fmt: { b: true, i: true, u: true, s: true, border: '#FF0000' } }),
      { r0: 0, c0: 1, r1: 9, c1: 1, type: 'text', text: 'táo', textOp: 'begins', fmt: { color: '#0070C0' } },
      A({ type: 'date', period: 'thisMonth', fmt: { fill: '#FFEB9C' } }),
      { r0: 0, c0: 1, r1: 9, c1: 1, type: 'dup', fmt: { fill: '#FFC7CE' }, more: [{ r0: 0, c0: 4, r1: 9, c1: 4 }] },
      A({ type: 'top', rank: 15, pct: true, fmt: { b: true } }),
      A({ type: 'below', eqAvg: true, fmt: { i: true } }),
      { r0: 0, c0: 3, r1: 9, c1: 3, type: 'noBlank', fmt: { fill: '#EEEEEE' } },
      A({ type: 'expr', formula: 'MOD(A1,20)=0', fmt: { fill: '#DDEBF7' } }),
      A({ type: 'bar', barColor: '#63C384', barSolid: true, showValue: false }),
      A({ type: 'scale', colors: ['#FFFFFF', '#5A8AC6'], vo: [{ t: 'num', v: '20' }, { t: 'percentile', v: '90' }] }),
      A({ type: 'icons', iconSet: '5Rating', reverse: true, vo: [{ t: 'percent', v: '0' }, { t: 'num', v: '30' }, { t: 'num', v: '50', gt: true }, { t: 'percentile', v: '80' }, { t: 'formula', v: '=$C$1*1.8' }] }),
      A({ type: 'icons', iconSet: '3Signs', thresholds: [0, 40, 70] }),
    ];
    s.cf = rules;
    const out = await writeXlsx([s], { cellValue: (i, a) => { try { return getValue(bookApi([s]), i, a) as string | number | boolean; } catch (e) { return { err: (e as Error).message }; } } });
    const p = join(OUT, 'cf-all.xlsx'); writeFileSync(p, out);
    const back = (await readXlsx(toBuf(out))).book[0].cf!;
    expect(back.map((x) => x.type)).toEqual(rules.map((x) => x.type));
    expect(back[0]).toMatchObject({ a: '=$C$1', fmt: { fill: '#FFC7CE', color: '#9C0006' }, stop: true });
    expect(back[1]).toMatchObject({ a: '20', b: '40', fmt: { b: true, i: true, u: true, s: true, border: '#FF0000' } });
    expect(back[2]).toMatchObject({ text: 'táo', textOp: 'begins', fmt: { color: '#0070C0' } });
    expect(back[3]).toMatchObject({ period: 'thisMonth' });
    expect(back[4].more).toEqual([{ r0: 0, c0: 4, r1: 9, c1: 4 }]);
    expect(back[5]).toMatchObject({ rank: 15, pct: true }); expect(back[6]).toMatchObject({ eqAvg: true });
    expect(back[8].formula).toBe('MOD(A1,20)=0');
    expect(back[9]).toMatchObject({ barColor: '#63C384', barSolid: true, showValue: false });
    expect(back[10].vo).toEqual([{ t: 'num', v: '20' }, { t: 'percentile', v: '90' }]);
    expect(back[11]).toMatchObject({ iconSet: '5Rating', reverse: true });
    expect(back[11].vo).toEqual([{ t: 'percent', v: '0' }, { t: 'num', v: '30' }, { t: 'num', v: '50', gt: true }, { t: 'percentile', v: '80' }, { t: 'formula', v: '=$C$1*1.8' }]);
    expect(back[12].thresholds).toEqual([0, 40, 70]); expect(back[12].vo).toBeUndefined();
    // openpyxl đọc được: số vùng/quy tắc và loại
    const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import json, sys
from openpyxl import load_workbook
ws = load_workbook(sys.argv[1]).active
rules = []
for cf in ws.conditional_formatting:
    for r in cf.rules: rules.append([str(cf.sqref), r.type, r.priority, bool(r.stopIfTrue), r.dxf is not None])
print(json.dumps(sorted(rules, key=lambda x: x[2])))
`, p]).toString());
    expect(info.map((x: unknown[]) => x[1])).toEqual(['cellIs', 'cellIs', 'beginsWith', 'timePeriod', 'duplicateValues', 'top10', 'aboveAverage', 'notContainsBlanks', 'expression', 'dataBar', 'colorScale', 'iconSet', 'iconSet']);
    expect(info[0]).toEqual(['A1:A10', 'cellIs', 1, true, true]);
    expect(info[4][0]).toBe('B1:B10 E1:E10');
  });
});
