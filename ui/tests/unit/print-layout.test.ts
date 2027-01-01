/* Đợt 4d: chia trang in Sheet (độ rộng cột thật, vùng in, hàng tiêu đề, ngắt trang, co giãn) và trang in Slide (toàn trang, ghi chú, phát tay, dàn ý); tài liệu in dùng chung */
import { describe, it, expect } from 'vitest';
import { layoutPages, pageHtml, parseArea, parseTitleRows, sheetPrintPages } from '../../src/apps/sheet/print';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import type { Book } from '../../src/apps/formula';
import { slidePrintPages } from '../../src/apps/slide/print';
import { defaultMaster, makeLayouts, newTransition, uid, type SlideT } from '../../src/apps/slide/model';
import { printDocument, expandHfCodes, splitHf } from '../../src/shell/print';

const mk = (rows: number, cols: number): SheetData => {
  const cells: SheetData['cells'] = {};
  for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) cells[String.fromCharCode(65 + c) + (r + 1)] = { v: r === 0 ? `Cột ${c + 1}` : String(r * 10 + c) };
  return { name: 'Dữ liệu', cells, setup: defaultSetup() };
};
const bookOf = (sd: SheetData): Book => ({ names: [sd.name], raw: (_s, a) => sd.cells[a]?.v ?? '' });

describe('Sheet – chia trang in', () => {
  it('A4 dọc lề 1,9/1,8 cm: ~6 cột 96px và ~41 hàng 24px một trang; 10 cột × 100 hàng → 2 cột trang × 3 hàng trang = 6 trang, xuống dưới trước', () => {
    const sd = mk(100, 10);
    const L = layoutPages(sd);
    expect(L.colChunks.length).toBe(2); expect(L.rowChunks.length).toBe(3); expect(L.pages.length).toBe(6);
    expect(L.pages[0].colList).toEqual(L.pages[1].colList); // trang 2 là hàng tiếp theo cùng nhóm cột
    // hàng 1 là hàng tiêu đề lặp lại (mặc định $1:$1): trang đầu in ở chỗ của nó (không lặp), từ trang 2 lặp lại ở đầu – như Excel
    expect(L.pages[0].titleRows).toEqual([]); expect(L.pages[0].rowList[0]).toBe(0);
    expect(L.pages[1].titleRows).toEqual([0]); expect(L.pages[1].rowList[0]).toBe(L.pages[0].rowList.length);
    expect(L.cpp).toBe(6);
  });
  it('vùng in, hàng tiêu đề lặp, ngắt trang thủ công, cột ẩn, co giãn vừa 1 trang', () => {
    const sd = mk(60, 6);
    sd.setup.printArea = 'B2:E50'; sd.setup.titleRows = '$1:$1';
    let L = layoutPages(sd);
    expect(L.pages[0].colList).toEqual([1, 2, 3, 4]);
    expect(L.pages[0].titleRows).toEqual([0]);
    expect(L.pages[0].rowList[0]).toBe(1);
    sd.breaks = { rows: [20], cols: [] };
    L = layoutPages(sd); expect(L.rowChunks[0][L.rowChunks[0].length - 1]).toBe(19); expect(L.rowChunks[1][0]).toBe(20);
    sd.colW = { 2: 0 }; L = layoutPages(sd); expect(L.pages[0].colList).toEqual([1, 3, 4]);
    sd.setup.scale = 'fitSheet'; sd.breaks = undefined; L = layoutPages(sd); expect(L.pages.length).toBe(1); expect(L.scale).toBeLessThan(1);
    expect(parseArea('$A$1:$C$3')).toEqual({ r0: 0, c0: 0, r1: 2, c1: 2 }); expect(parseArea('xyz')).toBeNull(); expect(parseTitleRows('$2:$3')).toEqual([1, 2]);
  });
  it('HTML trang in: bảng có giá trị, gộp ô, đầu/chân trang có mã, biểu đồ nổi; hàng ẩn do lọc bị bỏ', () => {
    const sd = mk(10, 3);
    sd.merges = [{ r0: 1, c0: 0, r1: 2, c1: 1 }]; sd.setup.header = '&LTrái&C&[Tab]&R&[Date]'; sd.setup.footer = 'Trang &[Page] / &[Pages]'; sd.setup.gridlines = true; sd.setup.headings = true;
    sd.charts = [{ spec: { type: 'col', title: 'BĐ', cats: ['a'], series: [{ name: 's', values: [1] }], legend: 'none', labels: false, grid: false, palette: 'default', w: 200, h: 120 }, x: 40 + 96 * 3, y: 24 + 24 * 2 }];
    const hidden = new Set([4]);
    const L = layoutPages(sd, hidden);
    const html = pageHtml({ book: bookOf(sd), si: 0, sd, pg: L.pages[0], pageNo: 1, pages: 1, file: 'x.xlsx', hidden });
    expect(html).toContain('Cột 1'); expect(html).toContain('>12<'); expect(html).not.toContain('>40<'); // hàng 5 (index 4) ẩn
    expect(html).toContain('rowspan="2" colspan="2"');
    expect(html).toContain('<span>Trái</span><span>Dữ liệu</span>'); expect(html).toContain('Trang 1 / 1');
    expect(html).toContain('po-obj'); expect(html).toContain('<svg');
    expect(html).toContain('<th>A</th>');
    const all = sheetPrintPages(bookOf(sd), [sd], [0], () => hidden, 'x.xlsx');
    expect(all.pages.length).toBe(1); expect(all.pw).toBe(210); expect(all.ph).toBe(297);
    expect(expandHfCodes('&P/&N &A', { page: 2, pages: 5, tab: 'T' })).toBe('2/5 T');
    expect(splitHf('&Ltrái&Rphải')).toEqual(['trái', '', 'phải']);
  });
});

const S = (p: Partial<SlideT> & { title: string }): SlideT => ({ id: uid(), layout: 'content', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition(), ...p });
const deck = { master: defaultMaster, layouts: makeLayouts(), hf: { date: false, dateAuto: true, dateFixed: '', num: true, footer: false, footerText: '', notOnTitle: true } };
describe('Slide – trang in', () => {
  const slides = Array.from({ length: 7 }, (_, i) => S({ title: `Trang ${i + 1}`, body: `Nội dung ${i + 1}`, notes: i === 0 ? 'Ghi chú người nói' : '', hidden: i === 6 }));
  it('toàn trang: mỗi trang chiếu một tờ A4 ngang, bỏ trang ẩn; bật in trang ẩn thì đủ 7', () => {
    const f = slidePrintPages(slides, deck, 'full', { title: 'Bài' });
    expect(f.pages.length).toBe(6); expect(f.pw).toBe(297); expect(f.ph).toBe(210); expect(f.pages[0]).toContain('Trang 1');
    expect(slidePrintPages(slides, deck, 'full', { title: 'Bài', hidden: true }).pages.length).toBe(7);
  });
  it('ghi chú: dọc, có ghi chú; phát tay 3 có dòng kẻ, 6 → 1 tờ, 9 → 1 tờ; dàn ý có tiêu đề', () => {
    const n = slidePrintPages(slides, deck, 'notes', { title: 'Bài' });
    expect(n.pw).toBe(210); expect(n.pages[0]).toContain('Ghi chú người nói');
    const h3 = slidePrintPages(slides, deck, 'h3', { title: 'Bài' }); expect(h3.pages.length).toBe(2); expect(h3.pages[0]).toContain('po-sl-lines');
    expect(slidePrintPages(slides, deck, 'h6', { title: 'Bài' }).pages.length).toBe(1);
    expect(slidePrintPages(slides, deck, 'h2', { title: 'Bài' }).pages.length).toBe(3);
    const o = slidePrintPages(slides, deck, 'outline', { title: 'Bài' }); expect(o.pages.length).toBe(1); expect(o.pages[0]).toContain('1. Trang 1'); expect(o.pages[0]).toContain('Nội dung 2');
  });
  it('tài liệu in dùng chung: @page đúng khổ, mỗi trang một .po-page', () => {
    const html = printDocument({ title: 'T', wMm: 210, hMm: 297, pages: ['<p>a</p>', '<p>b</p>'] });
    expect(html).toContain('@page { size: 210mm 297mm; margin: 0; }');
    expect((html.match(/class="po-page"/g) ?? []).length).toBe(2);
    expect(html).toContain('<title>T</title>');
  });
});
