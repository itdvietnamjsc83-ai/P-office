/* L8 (P2): Vẽ bảng bằng bút và Tẩy như Word: Chèn › Bảng › Vẽ bảng (con trỏ bút, kéo khung → bảng 1 ô), kẻ đường dọc/ngang
   trong bảng tách ô (đường ngắn chỉ tách ô nó đi qua – ô khác giãn colspan/rowspan), Bố cục bảng › Vẽ/Tẩy, Tẩy gộp ô, Esc thoát,
   Hoàn tác; lưu DOCX: python-docx đọc đúng lưới (gridSpan/vMerge, chiều cao hàng). */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p id="a">Đoạn đầu</p><p id="b"><br></p><p id="z">Đoạn cuối</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(300);
  const layer = '.draw-tbl-layer';
  const grid = () => page.evaluate(() => [...document.querySelectorAll('.body-ed table tr')].map((tr) => [...tr.cells].map((c) => `${c.colSpan}x${c.rowSpan}`).join(' ')));
  const drag = async (x0, y0, x1, y1) => { await page.mouse.move(x0, y0); await page.mouse.down(); await page.mouse.move((x0 + x1) / 2, (y0 + y1) / 2, { steps: 3 }); await page.mouse.move(x1, y1, { steps: 3 }); await page.mouse.up(); };

  step('Chèn › Bảng ▾ › Vẽ bảng: lớp vẽ với con trỏ bút; kéo khung 300×120 ở đoạn trống → bảng 1 ô');
  await page.click('nav.tabs button.tab:text-is("Chèn")');
  await page.click('.ribbon button[title="Bảng – tùy chọn"]');
  await page.click('.pop-menu button:has-text("Vẽ bảng")');
  await page.waitForSelector(layer);
  expect.ok((await page.$eval(layer, (e) => e.style.cursor)).includes('url('), 'con trỏ bút chì');
  await page.$eval('#b', (e) => e.scrollIntoView({ block: 'center' }));
  await page.waitForTimeout(150);
  const pb = await page.$eval('#b', (e) => { const r = e.getBoundingClientRect(); return { x: r.left, y: r.top }; });
  await drag(pb.x + 10, pb.y + 2, pb.x + 310, pb.y + 122);
  await page.waitForSelector('.body-ed table');
  expect.deepEqual(await grid(), ['1x1']);
  const tb = async () => page.$eval('.body-ed table', (t) => { const r = t.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; });
  await page.waitForTimeout(250); // trang từng trượt đi một đoạn bằng chiều cao bảng ngay sau khi vẽ
  let t = await tb();
  expect.ok(Math.abs(t.y - pb.y) < 12 && Math.abs(t.x - pb.x) < 12, 'bảng nằm đúng chỗ vẽ, trang đứng yên: ' + JSON.stringify([pb, t]));
  expect.ok(Math.abs(t.w - 300) < 30 && Math.abs(t.h - 120) < 30, JSON.stringify(t));
  expect.equal(await page.$eval('.body-ed table', (t) => t.previousElementSibling?.id), 'a', 'bảng nằm tại đoạn vẽ');

  step('Kẻ 2 đường dọc → 3 cột; kẻ đường ngang cả bảng → 2 hàng; đường ngang ngắn trong ô giữa hàng 2 → chỉ tách ô đó');
  await drag(t.x + t.w / 3, t.y + 4, t.x + t.w / 3, t.y + t.h - 4);
  await page.waitForFunction(() => document.querySelectorAll('.body-ed table td').length === 2);
  await drag(t.x + (2 * t.w) / 3, t.y + 4, t.x + (2 * t.w) / 3, t.y + t.h - 4);
  await page.waitForFunction(() => document.querySelectorAll('.body-ed table td').length === 3);
  t = await tb();
  await drag(t.x + 4, t.y + t.h / 2, t.x + t.w - 4, t.y + t.h / 2);
  await page.waitForFunction(() => document.querySelectorAll('.body-ed table tr').length === 2);
  expect.deepEqual(await grid(), ['1x1 1x1 1x1', '1x1 1x1 1x1']);
  t = await tb();
  const mid = await page.$eval('.body-ed table tr:nth-child(2) td:nth-child(2)', (c) => { const r = c.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; });
  await drag(mid.x + 4, mid.y + mid.h / 2, mid.x + mid.w - 4, mid.y + mid.h / 2);
  await page.waitForFunction(() => document.querySelectorAll('.body-ed table tr').length === 3);
  expect.deepEqual(await grid(), ['1x1 1x1 1x1', '1x2 1x1 1x2', '1x1'], 'ô trái/phải giãn rowspan, ô giữa tách đôi');

  step('Esc thoát vẽ; gõ chữ vào ô; Bố cục bảng › Tẩy: bấm đường giữa hai ô hàng 1 → gộp (colspan 2)');
  await page.keyboard.press('Escape');
  await page.waitForSelector(layer, { state: 'detached' });
  await page.click('.body-ed table tr:first-child td:first-child');
  await page.keyboard.type('Ô1');
  await page.click('nav.tabs button.tab:text-is("Bố cục bảng")');
  await page.click('.ribbon button:has(.rb-label:text-is("Tẩy"))');
  await page.waitForSelector(`${layer}.erase`);
  const c1 = await page.$eval('.body-ed table tr:first-child td:first-child', (c) => { const r = c.getBoundingClientRect(); return { x: r.right, y: r.top + r.height / 2 }; });
  await page.mouse.click(c1.x, c1.y);
  await page.waitForFunction(() => document.querySelector('.body-ed table tr:first-child td')?.colSpan === 2);
  expect.deepEqual(await grid(), ['2x1 1x1', '1x2 1x1 1x2', '1x1']);
  expect.equal(await page.$eval('.body-ed table tr:first-child td', (c) => c.textContent), 'Ô1', 'giữ nội dung khi gộp');
  expect.ok(await page.$eval('.ribbon button:has(.rb-label:text-is("Tẩy"))', (b) => b.classList.contains('active')), 'nút Tẩy đang bật');

  step('Tẩy đường ngang giữa ô giữa hàng 2 và 3 → gộp lại, lưới thu gọn còn 2 hàng');
  const c2 = await page.$eval('.body-ed table tr:nth-child(2) td:nth-child(2)', (c) => { const r = c.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.bottom }; });
  await page.mouse.click(c2.x, c2.y);
  await page.waitForFunction(() => document.querySelectorAll('.body-ed table tr').length === 2);
  expect.deepEqual(await grid(), ['2x1 1x1', '1x1 1x1 1x1']);
  await page.keyboard.press('Escape');

  step('Ctrl+Z hoàn tác lần gộp; Ctrl+Y làm lại');
  await page.click('#z');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => document.querySelectorAll('.body-ed table tr').length === 3);
  await page.keyboard.press('ControlOrMeta+y');
  await page.waitForFunction(() => document.querySelectorAll('.body-ed table tr').length === 2);

  step('Lưu DOCX → python-docx: bảng 2 hàng × 3 cột lưới, ô đầu gộp 2 cột, chiều cao hàng');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'draw-table.docx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, docx
d = docx.Document(sys.argv[1])
t = d.tables[0]
from docx.oxml.ns import qn
rows = []
for tr in t._tbl.tr_lst:
    rows.append([int(tc.tcPr.find(qn('w:gridSpan')).get(qn('w:val'))) if tc.tcPr is not None and tc.tcPr.find(qn('w:gridSpan')) is not None else 1 for tc in tr.tc_lst])
h = [tr.trPr.find(qn('w:trHeight')) is not None if tr.trPr is not None else False for tr in t._tbl.tr_lst]
print(json.dumps({'grid': len(t._tbl.tblGrid.gridCol_lst), 'rows': rows, 'h': h, 'first': t.cell(0, 0).text}))`, p]).toString());
  expect.equal(info.grid, 3);
  expect.deepEqual(info.rows, [[2, 1], [1, 1, 1]]);
  expect.equal(info.first, 'Ô1');
  expect.ok(info.h.some(Boolean), 'có chiều cao hàng');
  await page.screenshot({ path: join(out, 'writer-draw-table.png') });
};
