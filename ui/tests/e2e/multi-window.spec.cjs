/* 28/12/2026 – Nhiều tab, nhiều cửa sổ:
   W132 in đúng tài liệu của tab đang mở (trước đây luôn in tab đầu); C9 chọn nhiều tệp một lần khi Mở; C10 kéo tab thả sang cửa sổ khác, giữ phần
   chưa lưu; W133 một hộp Tìm và Thay thế đi theo cửa sổ đang dùng. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ', D = H + '.dlg:has-text("Tìm và Thay thế")';
  const files = ['mot', 'hai', 'ba'].map((n) => join(out, `mw-${n}.docx`));
  execFileSync('python3', ['-c', `import docx,sys
for f in sys.argv[1:]:
  d=docx.Document(); d.add_paragraph('Tài liệu '+f.split('-')[-1][:-5]+' có chữ alpha.'); d.save(f)`, ...files]);
  const names = (p) => p.$$eval('.doc-tab:not(.home) .dt-name', (e) => e.map((x) => x.textContent.trim()));
  const body = (p) => p.$eval(H + '.body-ed', (e) => e.textContent.trim());

  step('Mở: chọn ba tệp một lần → ba tab trong cùng cửa sổ');
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  expect.ok(ch.isMultiple(), 'hộp chọn tệp cho chọn nhiều'); await ch.setFiles(files);
  await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 3);
  expect.deepEqual(await names(page), ['mw-mot.docx', 'mw-hai.docx', 'mw-ba.docx']);

  step('Tệp › In ở tab nào thì xem trước và in đúng tài liệu của tab đó');
  for (const [i, k] of [[1, 'hai'], [2, 'ba'], [0, 'mot']]) {
    await page.locator('.doc-tab:not(.home)').nth(i).click(); await page.waitForFunction(([H, k]) => document.querySelector(H + '.body-ed')?.textContent.includes('Tài liệu ' + k), [H, k]);
    await page.click(H + '.body-ed'); await page.keyboard.press('ControlOrMeta+p');
    await page.waitForSelector(H + '.print-preview');
    await page.waitForFunction(([H, k]) => document.querySelector(H + '.print-preview')?.textContent.includes('Tài liệu ' + k), [H, k], { timeout: 6000 });
    await page.keyboard.press('Escape'); await page.waitForSelector(H + '.print-preview', { state: 'detached' });
  }

  step('kéo tab trong thanh tab: đổi thứ tự');
  const at = async (p, i) => { const b = await p.locator('.doc-tab:not(.home)').nth(i).boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2, b]; };
  { const [x, y] = await at(page, 0), [x2, , b2] = await at(page, 1); await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x2 + b2.width * 0.3, y, { steps: 5 }); await page.mouse.up(); }
  expect.deepEqual(await names(page), ['mw-hai.docx', 'mw-mot.docx', 'mw-ba.docx']);

  step('cửa sổ thứ hai: hộp Tìm và Thay thế đi theo sang, giữ chữ và tùy chọn, tìm trên tài liệu của cửa sổ đó');
  const p2 = await page.context().newPage(); p2.on('pageerror', (e) => { throw e; });
  await p2.goto(baseURL + '#writer'); await p2.waitForSelector(H + '.body-ed'); await p2.click(H + '.body-ed'); await p2.keyboard.type('Cửa sổ hai alpha alpha');
  const focus = async (p) => { await p.bringToFront(); await p.evaluate(() => window.dispatchEvent(new Event('focus'))); await p.waitForTimeout(150); };
  await focus(page); await page.click(H + '.body-ed'); await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector(D);
  await page.locator(D + ' .fr-body input').nth(0).fill('alpha'); await page.locator(D + ' .fr-body input').nth(1).fill('beta');
  await page.click(D + ' button:has-text("Thêm >>")'); await page.click(D + ' label:has-text("Phân biệt") input');
  await focus(p2); await p2.waitForSelector(D);
  expect.equal(await page.locator(D).count(), 0, 'cửa sổ cũ nhường hộp');
  expect.equal(await p2.locator(D + ' .fr-body input').nth(0).inputValue(), 'alpha'); expect.ok(await p2.locator(D + ' label:has-text("Phân biệt") input').isChecked(), 'giữ tùy chọn');
  expect.ok(await p2.evaluate((H) => !document.activeElement?.closest('.dlg'), H), 'không giành con trỏ của tài liệu vừa bấm');
  await p2.click(D + ' button:has-text("Thay tất cả")'); await p2.waitForFunction((H) => /Cửa sổ hai beta beta/.test(document.querySelector(H + '.body-ed').textContent), H);
  expect.ok(/alpha/.test(await body(page)), 'tài liệu ở cửa sổ kia không bị thay');
  await focus(page); await page.waitForSelector(D); expect.equal(await p2.locator(D).count(), 0);
  await page.click(D + ' button:has-text("Đóng")'); await focus(p2); expect.equal(await p2.locator(D).count(), 0, 'đã đóng thì không mở lại ở cửa sổ khác');

  step('kéo tab đang sửa dở thả vào thanh tab của cửa sổ hai: nội dung chưa lưu sang theo, tab cũ đóng');
  await p2.evaluate(() => { Object.defineProperty(window, 'screenX', { value: 3000, configurable: true }); Object.defineProperty(window, 'screenY', { value: 0, configurable: true }); Object.defineProperty(window, 'outerWidth', { get: () => innerWidth, configurable: true }); Object.defineProperty(window, 'outerHeight', { get: () => innerHeight, configurable: true }); });
  await focus(page); await page.locator('.doc-tab:not(.home)').nth(1).click(); await page.click(H + '.body-ed'); await page.keyboard.press('ControlOrMeta+End'); await page.keyboard.type(' CHƯA LƯU');
  await page.waitForSelector('.doc-tab.on:has-text("•")');
  const drop = async (i, sx, sy) => { // chuột ra ngoài cửa sổ: Playwright không gửi được nên phát sự kiện con trỏ với tọa độ màn hình
    const [x, y] = await at(page, i); await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + 20, y + 4, { steps: 3 });
    await page.evaluate(([sx, sy]) => { const el = document.querySelector('.doc-tab.dragging'); for (const t of ['pointermove', 'pointerup']) el.dispatchEvent(new PointerEvent(t, { bubbles: true, clientX: sx, clientY: sy, screenX: sx, screenY: sy, pointerId: 1, buttons: t === 'pointerup' ? 0 : 1 })); }, [sx, sy]);
    await page.mouse.up();
  };
  const strip = await p2.locator('.doc-tabs').boundingBox();
  await drop(1, 3000 + 500, strip.y + 15);
  await p2.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 2, null, { timeout: 8000 });
  await p2.waitForFunction((H) => /Tài liệu mot.*CHƯA LƯU/.test(document.querySelector(H + '.body-ed')?.textContent ?? ''), H);
  await p2.waitForSelector('.doc-tab.on:has-text("•")'); // vẫn báo chưa lưu
  await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 2);
  expect.deepEqual(await names(page), ['mw-hai.docx', 'mw-ba.docx']);
  step('thả ra chỗ không có cửa sổ nào: tab ở nguyên');
  await drop(0, 9000, 9000); await page.waitForTimeout(500);
  expect.deepEqual(await names(page), ['mw-hai.docx', 'mw-ba.docx']); expect.equal((await names(p2)).length, 2);
  await p2.close();
};
