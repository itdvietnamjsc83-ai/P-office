/* S24 – Thiết lập trang như Excel: co giãn % và vừa n × m trang, đầu/chân trang ba phần giữ định dạng, trang đầu/chẵn lẻ khác,
   lề đầu/chân trang, đen trắng, nháp, ghi chú cuối trang tính; đọc/ghi XLSX đủ các thuộc tính này */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { layoutPages, pageHtml, pickHf, sheetPrintPages } from '../../src/apps/sheet/print';
import { defaultSetup, scaleOf, type SheetData } from '../../src/apps/sheet/model';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { hfHtml } from '../../src/shell/print';
import { escHfText, joinHf } from '../../src/apps/sheet/setup-dialog';
import type { Book } from '../../src/apps/formula';

const mk = (rows: number, cols: number): SheetData => {
  const cells: SheetData['cells'] = {};
  for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) cells[(c < 26 ? String.fromCharCode(65 + c) : 'A' + String.fromCharCode(39 + c)) + (r + 1)] = { v: String(r * 100 + c) };
  return { name: 'Tính', cells, setup: { ...defaultSetup(), titleRows: '' } };
};
const bookOf = (sd: SheetData): Book => ({ names: [sd.name], raw: (_s, a) => sd.cells[a]?.v ?? '' });

describe('Co giãn khi in như Excel', () => {
  it('cách ghi cũ quy về % hoặc w × h trang', () => {
    const st = defaultSetup();
    expect(scaleOf(st)).toEqual({ kind: 'pct', pct: 100 });
    expect(scaleOf({ ...st, scale: 'fitCols' })).toEqual({ kind: 'fit', w: 1, h: 0 });
    expect(scaleOf({ ...st, scale: 'fitRows' })).toEqual({ kind: 'fit', w: 0, h: 1 });
    expect(scaleOf({ ...st, scale: 'pct', pct: 1000 })).toEqual({ kind: 'pct', pct: 400 });
  });
  it('tỉ lệ 50% in được gấp đôi cột và hàng mỗi trang; vừa 2 trang rộng × tự động cao', () => {
    const sd = mk(200, 30);
    const L100 = layoutPages(sd);
    sd.setup = { ...sd.setup, scale: 'pct', pct: 50 };
    const L50 = layoutPages(sd);
    expect(L50.scale).toBe(0.5);
    expect(L50.cpp).toBeGreaterThanOrEqual(L100.cpp * 2 - 1);
    expect(L50.pages.length).toBeLessThan(L100.pages.length / 2); // 25 trang → 9 trang
    sd.setup = { ...sd.setup, scale: 'fit', fitW: 2, fitH: 0 };
    const F = layoutPages(sd);
    expect(F.colChunks.length).toBeLessThanOrEqual(2);
    expect(F.scale).toBeLessThan(1);
    sd.setup = { ...sd.setup, scale: 'fit', fitW: 2, fitH: 3 };
    const G = layoutPages(sd);
    expect(G.colChunks.length).toBeLessThanOrEqual(2); expect(G.rowChunks.length).toBeLessThanOrEqual(3);
    // bảng nhỏ đã vừa thì không phóng to (như Excel: vừa trang chỉ thu nhỏ)
    const small = mk(5, 3); small.setup = { ...small.setup, scale: 'fit', fitW: 1, fitH: 1 };
    expect(layoutPages(small).scale).toBe(1);
  });
});

describe('Đầu trang / chân trang', () => {
  it('mã định dạng Excel thành chữ có định dạng; && là dấu &', () => {
    const h = hfHtml('&"Times New Roman,Bold"&14Báo cáo &P/&N &B&IR&&D&KFF0000 đỏ', { page: 3, pages: 9, tab: 'T' });
    expect(h).toContain("font-family:'Times New Roman'"); expect(h).toContain('font-weight:bold'); expect(h).toContain('font-size:14.0pt');
    expect(h).toContain('Báo cáo 3/9 '); expect(h).toContain('R&amp;D'); expect(h).toContain('color:#FF0000');
    expect(hfHtml('Trang &[Page] / &[Pages] – &[Tab]', { page: 1, pages: 2, tab: 'Sổ <1>' })).toBe('Trang 1 / 2 – Sổ &lt;1&gt;');
  });
  it('trang đầu khác, chẵn lẻ khác', () => {
    const st = { ...defaultSetup(), header: 'lẻ', footer: 'F', hfOddEven: true, evenHeader: 'chẵn', evenFooter: 'FE', hfFirst: true, firstHeader: 'đầu', firstFooter: '' };
    expect(pickHf(st, 1, 1)).toEqual(['đầu', '']);
    expect(pickHf(st, 2, 2)).toEqual(['chẵn', 'FE']);
    expect(pickHf(st, 3, 3)).toEqual(['lẻ', 'F']);
  });
  it('ghép ba phần và giữ chữ & người dùng gõ', () => {
    expect(joinHf(['', 'Giữa', ''])).toBe('Giữa');
    expect(joinHf(['A', '', 'C'])).toBe('&LA&RC');
    expect(escHfText('R&D và A&C &[Page] &B đậm &&')).toBe('R&&D và A&&C &[Page] &B đậm &&');
  });
  it('HTML trang in: đen trắng, nháp (không lưới, không đối tượng), lề đầu trang, trang ghi chú cuối', () => {
    const sd = mk(10, 3);
    sd.cells.B2.note = 'Kiểm tra lại số này';
    sd.setup = { ...sd.setup, blackWhite: true, draft: true, gridlines: true, hfMargins: [1.2, 0.5], header: '&L&[Tab]&RTrang &[Page]', comments: 'end' };
    sd.charts = [{ spec: { type: 'col', title: 'BĐ', cats: ['a'], series: [{ name: 's', values: [1] }], legend: 'none', labels: false, grid: false, palette: 'default', w: 200, h: 120 }, x: 100, y: 60 }];
    const L = layoutPages(sd);
    const html = pageHtml({ book: bookOf(sd), si: 0, sd, pg: L.pages[0], pageNo: 1, pages: 2, file: 'x.xlsx', hidden: new Set() });
    expect(html).toContain('po-sheet bw draft'); expect(html).not.toContain('po-grid lines'); expect(html).not.toContain('po-obj');
    expect(html).toContain('top:1.2cm'); expect(html).toContain('<span>Tính</span>'); expect(html).toContain('Trang 1');
    const all = sheetPrintPages(bookOf(sd), [sd], [0], () => new Set(), 'x.xlsx');
    expect(all.pages.length).toBe(2); expect(all.pages[1]).toContain('Kiểm tra lại số này'); expect(all.pages[1]).toContain('B2');
  });
  it('số trang bắt đầu (Số trang đầu tiên) dùng cho đánh số khi in', () => {
    const sd = mk(100, 3); sd.setup = { ...sd.setup, footer: 'Trang &[Page]', firstPage: '5' };
    const all = sheetPrintPages(bookOf(sd), [sd], [0], () => new Set(), 'x.xlsx');
    expect(all.pages[0]).toContain('Trang 5'); expect(all.pages[1]).toContain('Trang 6');
  });
});

describe('XLSX – thiết lập trang', () => {
  it('ghi rồi đọc lại đủ: tỉ lệ %, vừa n × m trang, đen trắng, nháp, ghi chú, lề đầu/chân trang, đầu/chân trang các loại', async () => {
    const sd = mk(5, 3);
    sd.setup = {
      ...sd.setup, scale: 'pct', pct: 75, blackWhite: true, draft: true, comments: 'end', hfMargins: [1.27, 0.64],
      header: '&L&"Arial,Bold"&14Công ty R&&D&C&[Tab]&RNgày &[Date]', footer: 'Trang &[Page] / &[Pages]',
      hfOddEven: true, evenHeader: '&RChẵn', evenFooter: '&LTrang &[Page]', hfFirst: true, firstHeader: 'Bìa', firstFooter: '', hfScale: false, hfAlign: false,
    };
    const sd2 = mk(3, 2); sd2.name = 'Hai'; sd2.setup = { ...sd2.setup, scale: 'fit', fitW: 2, fitH: 0 };
    const out = await writeXlsx([sd, sd2]);
    const zip = await JSZip.loadAsync(out);
    const x1 = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    expect(x1).toContain('scale="75"'); expect(x1).toContain('blackAndWhite="1"'); expect(x1).toContain('draft="1"'); expect(x1).toContain('cellComments="atEnd"');
    expect(x1).toContain('header="0.5"'); expect(x1).toContain('footer="0.252"');
    expect(x1).toContain('differentOddEven="1"'); expect(x1).toContain('differentFirst="1"'); expect(x1).toContain('scaleWithDoc="0"'); expect(x1).toContain('alignWithMargins="0"');
    expect(x1).toContain('<oddHeader>&amp;L&amp;&quot;Arial,Bold&quot;&amp;14Công ty R&amp;&amp;D&amp;C&amp;A&amp;RNgày &amp;D</oddHeader>');
    expect(x1).toContain('<oddFooter>&amp;CTrang &amp;P / &amp;N</oddFooter>');
    expect(x1).not.toContain('fitToPage');
    const x2 = await zip.file('xl/worksheets/sheet2.xml')!.async('string');
    expect(x2).toContain('fitToPage="1"'); expect(x2).toContain('fitToWidth="2"'); expect(x2).toContain('fitToHeight="0"');
    const back = await readXlsx(out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer);
    const s1 = back.book[0].setup, s2 = back.book[1].setup;
    expect(scaleOf(s1)).toEqual({ kind: 'pct', pct: 75 });
    expect(s1).toMatchObject({ blackWhite: true, draft: true, comments: 'end', hfOddEven: true, hfFirst: true, hfScale: false, hfAlign: false, header: sd.setup.header, footer: sd.setup.footer, evenHeader: '&RChẵn', evenFooter: '&LTrang &[Page]', firstHeader: 'Bìa' });
    expect(s1.hfMargins![0]).toBeCloseTo(1.27, 1); expect(s1.hfMargins![1]).toBeCloseTo(0.64, 1);
    expect(scaleOf(s2)).toEqual({ kind: 'fit', w: 2, h: 0 });
  });
  it('tệp Excel không có đầu/chân trang thì in trống (không gắn đầu/chân trang mặc định của P.Office)', async () => {
    const sd = mk(2, 2); sd.setup = { ...sd.setup, header: '', footer: '' };
    const out = await writeXlsx([sd]);
    const back = await readXlsx(out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer);
    expect(back.book[0].setup.header).toBe(''); expect(back.book[0].setup.footer).toBe('');
  });
});
