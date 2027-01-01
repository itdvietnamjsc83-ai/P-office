/* W172 (góp ý 10:49 31/12/2026): mục lục tự chạy theo đề mục; chỗ nào sai thì gõ sửa, chèn, xóa, đổi cấp, sửa số trang ngay trong mục lục mà
   nội dung bên dưới giữ nguyên. Cập nhật vẫn giữ chỗ sửa tay; có lệnh trả về như nội dung. Lưu DOCX, mở lại giữ nguyên, sửa tiếp được; Hoàn tác đúng. */
const { join } = require('path');
const { execFileSync } = require('child_process');
const W = require('./lib/wedit.cjs');
const PY = `
import sys
from docx import Document
d = Document()
d.add_paragraph('Mở đầu tài liệu')
for t, l in [('Một', 1), ('Một chấm một', 2), ('Một chấm hai', 2), ('Hai', 1), ('Hai chấm một', 2), ('Ba', 1)]:
    d.add_heading(t, l)
    d.add_paragraph('Nội dung của ' + t)
    if t == 'Hai': d.add_page_break()
d.add_paragraph('Phụ lục kèm theo')
d.save(sys.argv[1])
`;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(6000);
  const errs = []; page.on('pageerror', (e) => errs.push(e.message));
  const f = join(out, 'toc-manual.docx'); execFileSync('python3', ['-I', '-c', PY, f]);
  await W.openDocx(page, baseURL, f, /Mở đầu tài liệu/);
  const H = '.doc-host:not([hidden])', INP = `${H} textarea.toc-inp`;
  const rows = () => page.$$eval(`${H} .toc .toc-row`, (r) => r.map((x) => `${x.dataset.l}${x.querySelector('.toc-t').textContent.trim()}/${x.querySelector('.toc-p')?.textContent ?? ''}`).join(' | '));
  const heads = () => page.$$eval(`${H} .body-ed :is(h1,h2,h3)`, (r) => r.map((x) => x.tagName[1] + x.textContent.trim()).join(' | '));
  const cell = (t, part = '.toc-t') => page.locator(`${H} .toc .toc-row`).filter({ has: page.locator('.toc-t', { hasText: new RegExp(`^${t}$`) }) }).first().locator(part);
  const menu = async (t, ...path) => {
    await cell(t).click({ button: 'right' }); await page.waitForTimeout(120);
    for (const p of path) { await page.locator('.pop-menu').last().locator('[role="menuitem"]').filter({ hasText: p }).first().click(); await page.waitForTimeout(150); }
    await W.settle(page, 250);
  };
  const type = async (s) => { await page.locator(INP).fill(s); };
  const H0 = await heads();

  step('Chèn mục lục 2 cấp; bấm vào chữ một dòng → gõ sửa tại chỗ, đề mục trong bài giữ nguyên');
  await page.evaluate(() => { const ed = document.querySelector('.doc-host:not([hidden]) .body-ed'); const r = document.createRange(); r.setStart(ed.firstElementChild, 0); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); ed.focus(); });
  await page.click(`${H} nav.tabs button.tab:text-is("Tham chiếu")`);
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Mục lục")) .rb-caret`);
  await page.click('.pop-menu button:has-text("2 cấp")'); await W.settle(page, 600);
  const auto = await rows(); expect.equal(auto, '1Một/1 | 2Một chấm một/1 | 2Một chấm hai/1 | 1Hai/1 | 2Hai chấm một/2 | 1Ba/2');
  await cell('Một chấm hai').click(); expect.equal(await page.locator(INP).inputValue(), 'Một chấm hai');
  await type('Phần sửa tay'); await page.keyboard.press('Escape'); expect.equal(await rows(), auto, 'Esc: bỏ, không đổi gì');
  await cell('Một chấm hai').click(); await type('Phần sửa tay'); await page.keyboard.press('Tab'); await W.settle(page);
  expect.ok((await rows()).includes('3Phần sửa tay/1'), 'Tab: xuống cấp 3, giữ chữ vừa gõ: ' + await rows());
  await page.keyboard.press('Shift+Tab'); await W.settle(page);
  await page.keyboard.press('Enter'); await W.settle(page); await page.keyboard.type('Dòng thêm'); await page.keyboard.press('Enter'); await W.settle(page); await page.keyboard.type('Dòng thêm nữa');
  await page.locator(INP).blur(); await W.settle(page);
  let want = '1Một/1 | 2Một chấm một/1 | 2Phần sửa tay/1 | 2Dòng thêm/1 | 2Dòng thêm nữa/1 | 1Hai/1 | 2Hai chấm một/2 | 1Ba/2';
  expect.equal(await rows(), want); expect.equal(await heads(), H0, 'đề mục trong bài giữ nguyên');

  step('Menu: chèn phía trên, sửa số trang, xóa dòng, lên cấp; đầu menu ghi cấp và đã sửa tay');
  await menu('Hai', /^Chèn dòng/, /Phía trên/); await type('Trên Hai'); await page.locator(INP).blur(); await W.settle(page);
  await menu('Dòng thêm nữa', /^Xóa dòng này/); await menu('Ba', /^Xóa dòng này/);
  await menu('Trên Hai', /^Sửa số trang/); await type('9'); await page.keyboard.press('Enter'); await W.settle(page);
  await menu('Hai chấm một', /^Lên cấp 1/);
  want = '1Một/1 | 2Một chấm một/1 | 2Phần sửa tay/1 | 2Dòng thêm/1 | 1Trên Hai/9 | 1Hai/1 | 1Hai chấm một/2';
  expect.equal(await rows(), want);
  await cell('Phần sửa tay').click({ button: 'right' }); expect.equal((await page.locator('.pop-menu .pm-head').first().textContent()).trim(), 'Mục lục · dòng cấp 2 · đã sửa tay');
  expect.equal(await page.locator('.pop-menu [role="menuitem"]').filter({ hasText: /Dán|Phông chữ…|Chèn hàng/ }).count(), 0, 'chỉ lệnh của mục lục'); await page.keyboard.press('Escape');

  step('Cập nhật mục lục, sửa đề mục khác, thêm đề mục: chỗ sửa tay vẫn giữ, dòng khác tự chạy');
  await menu('Một', /^Cập nhật mục lục/); expect.equal(await rows(), want);
  await page.locator(`${H} .body-ed h2`).first().click(); await page.keyboard.press('End'); await page.keyboard.type(' mới'); await W.settle(page, 500);
  want = want.replace('Một chấm một', 'Một chấm một mới'); expect.equal(await rows(), want);

  step('Chọn đoạn trong văn bản để thêm: đoạn thường vào mục lục, có số trang, kiểu của đoạn không đổi');
  const look = () => page.evaluate(() => { const p = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed p')].find((x) => /^Phụ lục/.test(x.textContent)), c = getComputedStyle(p); return [c.fontSize, c.fontWeight, c.marginTop, c.textIndent, c.textAlign].join(); }), l0 = await look();
  await menu('Một', /^Chèn dòng/, /Chọn đoạn/); await page.locator(`${H} .body-ed p`).filter({ hasText: 'Phụ lục kèm theo' }).click(); await W.settle(page, 500);
  want += ' | 1Phụ lục kèm theo/2'; expect.equal(await rows(), want); expect.equal(await look(), l0);

  step('Hoàn tác từng bước rồi làm lại');
  await page.keyboard.press('Control+z'); await W.settle(page, 400); expect.equal(await rows(), want.replace(' | 1Phụ lục kèm theo/2', ''));
  await page.keyboard.press('Control+y'); await W.settle(page, 400); expect.equal(await rows(), want);

  step('Lưu, mở lại: nguyên các chỗ sửa tay; sửa tiếp, đổi nét nối, lưu và mở lại lần nữa');
  const g = join(out, 'toc-manual-2.docx'); await W.saveDocx(page, g); await page.goto('about:blank'); await W.openDocx(page, baseURL, g, /Mở đầu tài liệu/);
  expect.equal(await rows(), want, 'mở lại'); expect.ok(await page.$(`${H} .toc[data-tc]`), 'dòng đọc từ tệp');
  await menu('Dòng thêm', /^Sửa chữ dòng này/); await type('Dòng thêm (sửa)'); await page.keyboard.press('Enter'); await W.settle(page); await type('Chen'); await page.locator(INP).blur(); await W.settle(page);
  await menu('Một', /^Xuống cấp 2/); await menu('Hai chấm một', /^Xóa dòng này/);
  want = '2Một/1 | 2Một chấm một mới/1 | 2Phần sửa tay/1 | 2Dòng thêm \\(sửa\\)/1 | 2Chen/1 | 1Trên Hai/9 | 1Hai/1 | 1Phụ lục kèm theo/2'.replace(/\\/g, '');
  expect.equal(await rows(), want, 'sửa trên tệp đã lưu');
  await page.locator(`${H} .body-ed h1`).nth(1).click(); await page.keyboard.type('X'); await W.settle(page, 400); await page.keyboard.press('Control+z'); await W.settle(page, 400); expect.equal(await rows(), want, 'gõ trong bài rồi Hoàn tác');
  await menu('Một', /^Cập nhật mục lục/); expect.equal(await rows(), want, 'Cập nhật giữ chỗ sửa tay');
  await menu('Hai', /^Nối tới số trang/, /Gạch liền/); const cls = () => page.$$eval(`${H} .toc .toc-d`, (x) => [...new Set(x.map((e) => /dots|dash|line|none/.exec(e.className)?.[0]))].join()); expect.equal(await cls(), 'line');
  const h = join(out, 'toc-manual-3.docx'); await W.saveDocx(page, h); await page.goto('about:blank'); await W.openDocx(page, baseURL, h, /Mở đầu tài liệu/);
  expect.equal(await rows(), want, 'mở lại lần hai'); expect.equal(await cls(), 'line', 'nét nối còn khi mở lại');

  step('Trả một dòng về như nội dung; bỏ mọi chỗ sửa tay → đúng như mục lục tự động');
  await menu('Phần sửa tay', /^Trả dòng này/); expect.ok((await rows()).includes('2Một chấm hai/1'), await rows());
  await menu('Hai', /^Bỏ mọi chỗ/); expect.equal(await rows(), '1Một/1 | 2Một chấm một mới/1 | 2Một chấm hai/1 | 1Hai/1 | 2Hai chấm một/2 | 1Ba/2 | 1Phụ lục kèm theo/2');

  step('Áp dụng cho cả đề mục bên dưới: sửa chữ và đổi cấp trong mục lục thì đề mục đổi theo');
  await menu('Ba', /^Thay đổi áp dụng cho/, /Cả đề mục/); await page.keyboard.press('Escape'); await page.keyboard.press('Escape');
  await cell('Ba').click(); await type('Ba đổi'); await page.keyboard.press('Tab'); await W.settle(page, 500); await page.locator(INP).blur().catch(() => {}); await W.settle(page);
  expect.ok((await heads()).endsWith('2Ba đổi'), await heads()); expect.ok((await rows()).includes('2Ba đổi/2'), await rows());
  expect.equal(errs.length, 0, errs.join('\n'));
};
