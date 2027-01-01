import { describe, expect, it } from 'vitest';
import { allRange, mapParas, mapRuns, plainWithMarks, richOfPlain, runsIn, stepSize, wordAt, type PlainBase } from '../../src/apps/slide/textfmt';
import { plainOf, richXml } from '../../src/apps/slide/rich';

const base: PlainBase = { sz: 24, font: 'Calibri', color: '#1E293B', algn: 'l', ptPx: 1, anchor: 't', ins: [0, 0, 0, 0], lnPct: 1.45 / 1.2, bullets: true };

describe('Slide – định dạng chữ như PowerPoint', () => {
  it('Tăng/Giảm cỡ phông theo danh sách cỡ của PowerPoint', () => {
    expect(stepSize(18, 1)).toBe(20); expect(stepSize(28, 1)).toBe(32); expect(stepSize(10, 1)).toBe(10.5);
    expect(stepSize(96, 1)).toBe(100); expect(stepSize(100, -1)).toBe(96); expect(stepSize(8, -1)).toBe(7); expect(stepSize(44, -1)).toBe(40);
  });
  it('chữ thường → Rich: "• " và "1. " thành dấu đầu dòng thật, "  – " thành cấp 2; cut cho biết số ký tự bỏ ở đầu dòng', () => {
    const { rich, cut } = richOfPlain('• Một\n  – Hai\n1. Ba\n2. Bốn', base);
    expect(rich.paras.map((p) => [p.lvl, p.bu?.ch ?? p.bu?.auto ?? null, p.runs.map((r) => r.t).join('')])).toEqual([[0, '•', 'Một'], [1, null, 'Hai'], [0, 'arabicPeriod', 'Ba'], [0, 'arabicPeriod', 'Bốn']]);
    expect(cut).toEqual([2, 4, 3, 3]);
    expect(rich.paras[0].marL).toBe(27); expect(rich.paras[0].indent).toBe(-27);
    expect(plainOf(rich)).toBe('Một\n  – Hai\nBa\nBốn');
    expect(plainWithMarks(rich)).toBe('• Một\n  – Hai\n1. Ba\n2. Bốn');
  });
  it('áp định dạng cho đúng phần bôi đen (tách và gộp đoạn chữ), nhiều đoạn văn', () => {
    const { rich } = richOfPlain('Hoàn thành khung giao diện\nWriter, Sheet', base);
    const r1 = mapRuns(rich, [0, 17], [0, 21], (x) => ({ ...x, b: true }));
    expect(r1.paras[0].runs.map((x) => [x.t, !!x.b])).toEqual([['Hoàn thành khung ', false], ['giao', true], [' diện', false]]);
    const r2 = mapRuns(r1, [0, 17], [0, 21], (x) => ({ ...x, b: undefined }));
    expect(r2.paras[0].runs.map((x) => x.t)).toEqual(['Hoàn thành khung giao diện']); // bỏ đậm → gộp lại một đoạn chữ
    const r3 = mapRuns(rich, [1, 6], [0, 22], (x) => ({ ...x, sz: 40 })); // vùng chọn ngược (kéo từ dưới lên)
    expect(r3.paras.map((p) => p.runs.map((x) => [x.t, x.sz]))).toEqual([[['Hoàn thành khung giao ', 24], ['diện', 40]], [['Writer', 40], [', Sheet', 24]]]);
    expect(runsIn(r1, [0, 18], [0, 18]).map((x) => x.t)).toEqual(['giao']); // con trỏ: đoạn chữ chứa con trỏ
    expect(runsIn(r1, [0, 16], [0, 19]).map((x) => x.t)).toEqual(['Hoàn thành khung ', 'giao']);
    const [a, f] = allRange(rich); expect([a, f]).toEqual([[0, 0], [1, 13]]);
    expect(mapParas(rich, [1, 2], [1, 2], (p) => ({ ...p, algn: 'ctr' })).paras.map((p) => p.algn)).toEqual(['l', 'ctr']);
  });
  it('con trỏ giữa từ → cả từ (tiếng Việt có dấu); ở đầu/cuối từ hoặc giữa khoảng trắng → không', () => {
    const { rich } = richOfPlain('Gõ tiếng Việt', base);
    expect(wordAt(rich, [0, 5])).toEqual([[0, 3], [0, 8]]);
    expect(wordAt(rich, [0, 3])).toBeNull(); expect(wordAt(rich, [0, 8])).toBeNull();
  });
  it('ghi PPTX: đoạn tạo mới ghi rõ dấu đầu dòng, lề treo, cấp; giãn dòng chỉ để hiển thị không ghi, giãn dòng người dùng chọn thì ghi a:lnSpc', () => {
    const { rich } = richOfPlain('• Một\nHai', base);
    const xml = richXml({ ...rich, paras: rich.paras.map((p, i) => (i === 1 ? { ...p, ln: { pct: 1.5 } } : p)) });
    expect(xml).toMatch(/<a:pPr[^>]*marL="342900"[^>]*indent="-342900"[^>]*><a:buFont typeface="Arial"\/><a:buChar char="•"\/><\/a:pPr>/);
    expect(xml).toMatch(/<a:pPr algn="l"><a:lnSpc><a:spcPct val="150000"\/><\/a:lnSpc><a:buNone\/><\/a:pPr>/);
    expect(xml.match(/lnSpc/g)?.length).toBe(2);
  });
});
