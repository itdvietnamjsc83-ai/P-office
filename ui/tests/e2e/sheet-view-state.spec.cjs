/* Cách xem riêng từng trang tính (thu phóng, đường lưới, tiêu đề, Xem ngắt trang) giữ khi chuyển trang và khi lưu – mở lại;
   phím cách bật/tắt hộp kiểm; danh sách lọc xếp theo số. */
const { join } = require('node:path');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])';
  const tab = (n) => page.click(`${H} nav.tabs button.tab:text-is("${n}")`);
  const btn = (n) => page.locator(`${H} .ribbon button:has(.rb-label:text-is("${n}"))`).first().click();
  const go = async (a) => { const b = page.locator(H + ' .namebox').first(); await b.fill(a); await b.press('Enter'); };
  const put = async (a, v) => { await go(a); await page.keyboard.type(v); await page.keyboard.press('Enter'); };
  const sheet = async (n) => { await page.locator(`${H} .sheet-tabs button`).filter({ hasText: n }).first().click(); await page.waitForTimeout(150); };
  const st = () => page.evaluate((H) => [document.querySelector(H + ' .grid').className, [...document.querySelectorAll(H + ' *')].filter((e) => !e.children.length && /^\d+%$/.test(e.textContent) && e.getClientRects().length).map((e) => e.textContent).pop()], H);
  await page.goto(baseURL); await page.click('.launch-sheet'); await page.waitForSelector(H + ' td[data-a]');

  step('trang 2: Xem ngắt trang, ẩn đường lưới, phóng 110%; trang 1 không đổi theo');
  await put('A1', '1'); await page.locator(H + ' .sheet-tabs .add').click(); await put('A1', '2');
  const b0 = await st();
  await tab('Xem'); await btn('Xem ngắt trang'); await btn('Đường lưới');
  await page.mouse.move(600, 500); await page.keyboard.down('Control'); await page.mouse.wheel(0, -100); await page.keyboard.up('Control'); await page.waitForTimeout(200);
  const a = await st(); expect.ok(/view-break nogrid/.test(a[0]) && a[1] !== '100%', a.join(' '));
  await sheet('Trang 1'); expect.deepEqual(await st(), b0); await sheet('Trang 2'); expect.deepEqual(await st(), a);

  step('lưu – mở lại hai lần');
  for (let k = 0; k < 2; k++) {
    const f = join(out, `xem-${k}.xlsx`); const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); await d.saveAs(f);
    await page.goto(baseURL); const [c] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await c.setFiles(f); await page.waitForSelector(`${H} .sheet-tabs button:has-text("Trang 2")`); await page.waitForTimeout(400);
    expect.deepEqual(await st(), a); await sheet('Trang 1'); expect.deepEqual(await st(), b0); await sheet('Trang 2');
  }

  step('danh sách lọc cột số xếp từ nhỏ đến lớn');
  await sheet('Trang 1'); for (const [i, v] of ['Số', '100', '9', '20', '3'].entries()) await put('A' + (i + 1), v);
  await go('A1:A5'); await page.keyboard.press('Control+Shift+L'); await page.waitForTimeout(200); await go('A1'); await page.keyboard.press('Alt+ArrowDown'); await page.waitForTimeout(250);
  const vals = await page.$$eval('.flt-list label', (l) => l.map((e) => e.textContent.trim()).filter((x) => /^\d+$/.test(x)));
  expect.deepEqual(vals, ['3', '9', '20', '100']);
  await page.keyboard.press('Escape');

  step('phím cách bật/tắt hộp kiểm');
  await go('C2'); await tab('Chèn'); await btn('Hộp kiểm'); await go('C2'); await page.keyboard.press('Space'); await page.waitForTimeout(100);
  const v = () => page.locator(H + ' textarea.fx-input').last().inputValue();
  expect.equal((await v()).toUpperCase(), 'TRUE'); await page.keyboard.press('Space'); await page.waitForTimeout(100); expect.equal((await v()).toUpperCase(), 'FALSE');
};
