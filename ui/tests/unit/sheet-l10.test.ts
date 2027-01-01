// L10 (P2): ghi/đọc XLSX cho Nhận xét luồng (threadedComments + persons + comments.xml thay thế),
// Dạng xem tùy chỉnh (customWorkbookViews/customSheetViews) và Ảnh nền trang tính (<picture r:id>).
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { defaultSetup, type CustomView, type SheetData } from '../../src/apps/sheet/model';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';

const ab = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const files = async (u: Uint8Array) => Object.keys((await JSZip.loadAsync(u)).files).filter((n) => !n.endsWith('/'));
const part = async (u: Uint8Array, re: RegExp) => { const z = await JSZip.loadAsync(u); const n = Object.keys(z.files).find((k) => re.test(k) && !k.endsWith('/')); return n ? z.file(n)!.async('string') : ''; };

const book = (): SheetData[] => [{
  name: 'Chi phí', setup: defaultSetup(),
  cells: {
    A1: { v: 'Mục', note: 'Ghi chú cũ' },
    B2: { v: '1200', cmt: { id: '{A0000000-0000-0000-0000-000000000001}', author: 'Lan Anh', time: '2026-12-17T09:30', text: 'Kiểm tra lại', done: true,
      replies: [{ id: '{A0000000-0000-0000-0000-000000000002}', author: 'Minh', time: '2026-12-17T10:05', text: 'Đã kiểm tra' }, { id: '{A0000000-0000-0000-0000-000000000003}', author: 'Lan Anh', time: '2026-12-17T10:07', text: 'Cảm ơn <bạn> & nhóm' }] } },
    C3: { v: '', cmt: { id: '{A0000000-0000-0000-0000-000000000004}', author: 'Minh', time: '2026-12-17T11:00', text: 'Ô trống có nhận xét', replies: [] } },
  },
}];

describe('Nhận xét luồng XLSX', () => {
  it('ghi threadedComments + persons + comments.xml thay thế, đọc lại đủ luồng/trả lời/đã giải quyết', async () => {
    const out = await writeXlsx(book(), { names: {}, active: 0 });
    const names = await files(out);
    expect(names.some((n) => /^xl\/threadedComments\/threadedComment\d+\.xml$/.test(n))).toBe(true);
    expect(names).toContain('xl/persons/person.xml');
    const tc = await part(out, /threadedComments\//);
    expect(tc.match(/<threadedComment /g)).toHaveLength(4);
    expect(tc).toMatch(/ref="B2" dT="2026-12-17T09:30:00.00" personId="\{[^"]+\}" id="\{A0000000-0000-0000-0000-000000000001\}" done="1"/);
    expect(tc).toContain('Cảm ơn &lt;bạn&gt; &amp; nhóm');
    const ppl = await part(out, /persons\/person\.xml$/);
    expect(ppl.match(/<person /g)).toHaveLength(2);
    const cm = await part(out, /^xl\/comments\d*\.xml$/);
    expect(cm.match(/<author>tc=/g)).toHaveLength(2);
    expect(cm).toContain('Ghi chú cũ');
    const f = await readXlsx(ab(out));
    const c = f.book[0].cells;
    expect(c.A1.note).toBe('Ghi chú cũ');
    expect(c.B2.note).toBeUndefined(); // chú thích thay thế không thành ghi chú
    expect(c.B2.cmt).toMatchObject({ author: 'Lan Anh', text: 'Kiểm tra lại', done: true, time: '2026-12-17T09:30' });
    expect(c.B2.cmt!.replies.map((r) => [r.author, r.text])).toEqual([['Minh', 'Đã kiểm tra'], ['Lan Anh', 'Cảm ơn <bạn> & nhóm']]);
    expect(c.C3.cmt?.text).toBe('Ô trống có nhận xét');
  });
  it('lưu đè lên tệp đã mở (keep): không nhân đôi luồng, persons; xóa hết nhận xét thì bỏ phần threadedComments và persons', async () => {
    const out = await writeXlsx(book(), { names: {}, active: 0 });
    const f = await readXlsx(ab(out));
    const again = await writeXlsx(f.book, { names: {}, active: 0, keep: ab(out) });
    expect((await part(again, /threadedComments\//)).match(/<threadedComment /g)).toHaveLength(4);
    expect((await part(again, /persons\/person\.xml$/)).match(/<person /g)).toHaveLength(2);
    const g = await readXlsx(ab(again));
    expect(g.book[0].cells.B2.cmt?.replies).toHaveLength(2);
    for (const k of ['B2', 'C3']) delete g.book[0].cells[k].cmt;
    const none = await writeXlsx(g.book, { names: {}, active: 0, keep: ab(again) });
    const n2 = await files(none);
    expect(n2.some((n) => n.includes('threadedComment'))).toBe(false);
    expect(n2).not.toContain('xl/persons/person.xml');
    const ct = await part(none, /^\[Content_Types\]\.xml$/);
    expect(ct).not.toMatch(/threadedcomments|person\+xml/);
    expect((await readXlsx(ab(none))).book[0].cells.A1.note).toBe('Ghi chú cũ');
  });
  it('ô có cả ghi chú và nhận xét: ghi chú được giữ (Excel không cho cả hai)', async () => {
    const b = book(); b[0].cells.A1.cmt = { id: '{B0000000-0000-0000-0000-000000000001}', author: 'X', time: '2026-12-17T08:00', text: 'trùng', replies: [] };
    const f = await readXlsx(ab(await writeXlsx(b, { names: {}, active: 0 })));
    expect(f.book[0].cells.A1.note).toBe('Ghi chú cũ');
    expect(f.book[0].cells.A1.cmt).toBeUndefined();
  });
});

describe('Dạng xem tùy chỉnh XLSX', () => {
  const views: CustomView[] = [{
    guid: '{C0000000-0000-0000-0000-000000000001}', name: 'Rút gọn', active: 'Chi phí', print: true, hidden: true, po: true,
    sheets: { 'Chi phí': { zoom: 130, freeze: { r: 1, c: 1 }, sel: 'A3:B4', grid: false, hidCols: [2], hidRows: [], filter: null, setup: defaultSetup(), breaks: null } },
  }];
  it('ghi customWorkbookViews + customSheetView; đọc lại đủ ảnh chụp từng trang', async () => {
    const out = await writeXlsx(book(), { names: {}, active: 0, views });
    const wb = await part(out, /^xl\/workbook\.xml$/);
    expect(wb).toMatch(/<customWorkbookViews><customWorkbookView name="Rút gọn" guid="\{C0000000-0000-0000-0000-000000000001\}"/);
    const sx = await part(out, /^xl\/worksheets\/sheet1\.xml$/);
    expect(sx).toMatch(/<customSheetView guid="\{C0000000-0000-0000-0000-000000000001\}" scale="130" showGridLines="0" hiddenColumns="1"/);
    expect(sx).toContain('<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>');
    const f = await readXlsx(ab(out));
    expect(f.views?.map((v) => v.name)).toEqual(['Rút gọn']);
    const sn = f.views![0].sheets['Chi phí'];
    expect(sn).toMatchObject({ zoom: 130, freeze: { r: 1, c: 1 }, sel: 'A3:B4', grid: false, hidCols: [2] });
    // views undefined = giữ nguyên phần gốc khi lưu đè
    const again = await writeXlsx(f.book, { names: {}, active: 0, keep: ab(out) });
    expect(await part(again, /^xl\/workbook\.xml$/)).toContain('customWorkbookView name="Rút gọn"');
    // danh sách rỗng = xóa hết
    const none = await writeXlsx(f.book, { names: {}, active: 0, keep: ab(out), views: [] });
    expect(await part(none, /^xl\/workbook\.xml$/)).not.toContain('customWorkbookView');
    expect(await part(none, /^xl\/worksheets\/sheet1\.xml$/)).not.toContain('customSheetView');
  });
});

describe('Ảnh nền trang tính XLSX', () => {
  it('ghi <picture r:id> + xl/media; đọc lại; lưu đè giữ ảnh cũ; xóa nền thì bỏ ảnh', async () => {
    const b = book(); b[0].bg = { src: PNG, w: 1, h: 1 };
    const out = await writeXlsx(b, { names: {}, active: 0 });
    expect(await part(out, /^xl\/worksheets\/sheet1\.xml$/)).toMatch(/<picture r:id="rId\d+"\/>/);
    expect((await files(out)).filter((n) => n.startsWith('xl/media/'))).toEqual(['xl/media/image1.png']);
    const f = await readXlsx(ab(out));
    expect(f.book[0].bg).toMatchObject({ src: PNG, w: 1, h: 1 });
    expect(f.book[0].bg?.rid).toBeTruthy();
    const again = await writeXlsx(f.book, { names: {}, active: 0, keep: ab(out) });
    expect((await files(again)).filter((n) => n.startsWith('xl/media/'))).toEqual(['xl/media/image1.png']);
    delete f.book[0].bg;
    const none = await writeXlsx(f.book, { names: {}, active: 0, keep: ab(again) });
    expect(await part(none, /^xl\/worksheets\/sheet1\.xml$/)).not.toContain('<picture');
    expect((await files(none)).filter((n) => n.startsWith('xl/media/'))).toEqual([]);
  });
});
