/* Bản di động (kế hoạch 3.19, Mục 7.10): điện thoại dạng thanh, màn ngoài / màn trong máy gập (Galaxy Z Fold 6/7/8, iPhone Duo).
   Chạy trong trình duyệt với ?ff=phone (coi như máy cảm ứng, bố cục theo bề rộng):
   - điện thoại 412×915: thanh lệnh dưới đáy thay Ribbon, trang vừa màn hình, bảng lệnh trượt lên rồi tự thu lại;
   - mở máy gập (884×1000) → bố cục máy tính bảng có Ribbon, chữ đang soạn còn nguyên (không tải lại); gập lại → về điện thoại;
   - chạm giữ → menu ngữ cảnh; Sheet nhập công thức; Slide dải hình thu nhỏ, ngăn hiệu ứng đóng sẵn;
   - máy tính (không ?ff) giữ nguyên giao diện cũ. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const ctx = await browser.newContext({ viewport: { width: 412, height: 915 }, hasTouch: true, isMobile: true });
  const page = await ctx.newPage();
  const errors = [];
  page.on('pageerror', (e) => errors.push(e.message));
  const url = baseURL + '?ff=phone';

  step('Center trên điện thoại: html[data-ff=phone], ô ứng dụng xếp 2 cột');
  await page.goto(url);
  await page.waitForSelector('.launch-writer');
  expect.equal(await page.evaluate(() => document.documentElement.dataset.ff), 'phone');
  const cols = await page.locator('.launch-row').evaluate((e) => getComputedStyle(e).gridTemplateColumns.split(' ').length);
  expect.equal(cols, 2, 'Center: 2 cột');

  step('Writer trên điện thoại: không có Ribbon, có thanh lệnh dưới đáy, trang A4 vừa bề rộng');
  await page.click('.launch-writer');
  await page.waitForSelector('.m-bar');
  expect.equal(await page.locator('nav.tabs').count(), 0, 'không có hàng tab Ribbon');
  expect.equal(await page.locator('.doc-tabs').isVisible(), false, 'ẩn thanh tab tệp');
  const pw = await page.locator('.body-sec').first().evaluate((e) => e.getBoundingClientRect().width);
  expect.ok(pw <= 412 && pw > 300, 'trang vừa màn hình: ' + pw);
  expect.equal(await page.locator('.pane.left').count(), 0, 'ngăn Dẫn hướng đóng sẵn');

  step('Gõ chữ, mở bảng lệnh Trang đầu, chạm Đậm → bảng tự thu lại, chữ đậm');
  await page.locator('.body-ed p').first().click();
  await page.keyboard.type('Soạn trên điện thoại');
  await page.keyboard.down('Shift'); for (let i = 0; i < 9; i++) await page.keyboard.press('ArrowLeft'); await page.keyboard.up('Shift');
  await page.locator('.m-tab', { hasText: 'Trang đầu' }).click();
  await page.waitForSelector('.m-sheet');
  const btnH = await page.locator('.m-sheet .rb-btn').first().evaluate((e) => e.getBoundingClientRect().height);
  expect.ok(btnH >= 38, 'nút trong bảng lệnh đủ lớn để chạm: ' + btnH);
  await page.locator('.m-sheet button[title^="Đậm"]').first().click();
  await page.waitForTimeout(100);
  expect.equal(await page.locator('.m-sheet').count(), 0, 'bảng lệnh tự thu lại');
  const bold = await page.evaluate(() => [...document.querySelectorAll('.body-ed b, .body-ed strong, .body-ed span')].some((e) => /thoại/.test(e.textContent) && (e.tagName === 'B' || e.tagName === 'STRONG' || +getComputedStyle(e).fontWeight >= 600)));
  expect.ok(bold, 'chữ đã đậm');

  step('Mở máy gập (màn trong 884×1000) → bố cục máy tính bảng có Ribbon, chữ còn nguyên');
  await page.evaluate(() => { window.__noReload = 1; });
  await page.setViewportSize({ width: 884, height: 1000 });
  await page.waitForSelector('nav.tabs');
  expect.equal(await page.evaluate(() => document.documentElement.dataset.ff), 'tablet');
  expect.equal(await page.locator('.m-bar').count(), 0, 'không còn thanh lệnh dưới đáy');
  expect.ok(await page.locator('.ribbon').isVisible(), 'Ribbon hiện');
  expect.equal(await page.evaluate(() => window.__noReload), 1, 'không tải lại trang');
  expect.ok((await page.locator('.body-ed').innerText()).includes('Soạn trên điện thoại'), 'chữ đang soạn còn nguyên');

  step('Gập lại (màn ngoài 412×915) → về bố cục điện thoại, thu phóng lại vừa màn hình');
  await page.setViewportSize({ width: 412, height: 915 });
  await page.waitForSelector('.m-bar');
  expect.ok((await page.locator('.body-ed').innerText()).includes('Soạn trên điện thoại'));
  const pw2 = await page.locator('.body-sec').first().evaluate((e) => e.getBoundingClientRect().width);
  expect.ok(pw2 <= 412, 'trang vừa màn ngoài: ' + pw2);

  step('Chạm giữ trên trang → menu ngữ cảnh như chuột phải');
  const box = await page.locator('.body-ed p').first().boundingBox();
  const cdp = await ctx.newCDPSession(page);
  const pt = { x: Math.round(box.x + 20), y: Math.round(box.y + box.height / 2) };
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [pt] });
  await page.waitForTimeout(700);
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
  await page.waitForSelector('.pop-menu', { timeout: 3000 });
  await page.keyboard.press('Escape');

  step('Sheet trên điện thoại: nhập công thức =2+3 → 5');
  await page.goto('about:blank'); await page.goto(url + '#sheet');
  await page.waitForSelector('.cells td');
  expect.ok(await page.locator('.m-bar').isVisible(), 'Sheet có thanh lệnh dưới đáy');
  await page.locator('td[data-a="A1"]:visible').last().click();
  await page.keyboard.type('=2+3'); await page.keyboard.press('Enter');
  expect.equal((await page.locator('td[data-a="A1"]:visible').last().innerText()).trim(), '5');

  step('Slide trên điện thoại: dải hình thu nhỏ, ngăn hiệu ứng đóng, trang chiếu vừa màn hình');
  await page.goto('about:blank'); await page.goto(url + '#slide');
  await page.waitForSelector('.thumbs .thumb');
  expect.equal(await page.locator('.pane.right').count(), 0, 'ngăn hiệu ứng đóng sẵn');
  const tb = await page.locator('.thumbs').boundingBox();
  expect.ok(tb.width > 380 && tb.height < 140, 'dải hình thu nhỏ nằm ngang');
  await ctx.close();
  expect.deepEqual(errors, [], 'không lỗi trên trang');

  step('Máy tính (không ?ff): giữ nguyên Ribbon, không có thanh lệnh di động');
  const d = await browser.newContext({ viewport: { width: 1366, height: 820 } });
  const p2 = await d.newPage();
  await p2.goto(baseURL + '#writer');
  await p2.waitForSelector('nav.tabs');
  expect.equal(await p2.locator('.m-bar').count(), 0);
  expect.equal(await p2.evaluate(() => document.documentElement.dataset.ff), 'desktop');
  await d.close();
};
