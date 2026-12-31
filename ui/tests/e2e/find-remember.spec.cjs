/* 31/12/2026 – Tìm và Thay thế nhớ nội dung: đóng hộp rồi mở lại, mở thêm tệp khác, sang Sheet, Slide, cửa sổ khác vẫn còn chữ tìm, chữ thay và
   danh sách những lần tìm; đóng hết mọi tệp ở mọi cửa sổ thì quên. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ', D = H + '.dlg:has-text("Tìm và Thay thế")';
  const I = (p, i) => p.locator(D + ' .fr-hist input').nth(i), B = (p, i) => p.locator(D + ' .fr-hist-b').nth(i);
  const labels = (p) => p.$$eval('.popmenu .pm-label, .pm-label', (e) => e.map((x) => x.textContent));
  const wr = async (p, t) => { if (await p.locator('.doc-tab.home').count()) await p.click('.doc-tab.home'); await p.click('.launch-writer'); await p.waitForSelector(H + '.body-ed'); await p.click(H + '.body-ed'); await p.keyboard.type(t); };
  const shut = async (p) => { while (await p.locator('.doc-tab:not(.home)').count()) { await p.locator('.doc-tab:not(.home) .dt-x').last().click(); const n = p.locator('button:has-text("Không lưu")'); if (await n.waitFor({ timeout: 1500 }).then(() => 1, () => 0)) await n.last().click(); await p.waitForTimeout(150); } };

  step('Writer: thay hai cặp chữ rồi đóng hộp');
  await page.goto(baseURL); await wr(page, 'mèo chó gà mèo chó');
  await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector(D);
  for (const [f, r] of [['mèo', 'hổ'], ['chó', 'sói']]) { await I(page, 0).fill(f); await I(page, 1).fill(r); await page.click(D + ' button:has-text("Thay tất cả")'); await page.waitForFunction(([H, f]) => !document.querySelector(H + '.body-ed').textContent.includes(f), [H, f]); }
  await page.click(D + ' button:has-text("Đóng")'); await page.waitForSelector(D, { state: 'detached' });

  step('mở lại hộp: chữ còn nguyên; danh sách có đủ hai cặp, chọn một cặp thì lấy cả chữ tìm và chữ thay');
  await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector(D);
  expect.deepEqual([await I(page, 0).inputValue(), await I(page, 1).inputValue()], ['chó', 'sói']);
  await B(page, 0).click(); await page.waitForSelector('.pm-label');
  expect.deepEqual((await labels(page)).slice(0, 2), ['chó', 'mèo']);
  await page.screenshot({ path: process.env.SHOT ? process.env.SHOT + '-list.png' : join(out, 'find-remember.png') });
  await page.locator('.pm-label', { hasText: 'mèo' }).click();
  expect.deepEqual([await I(page, 0).inputValue(), await I(page, 1).inputValue()], ['mèo', 'hổ']);
  await page.click(D + ' button:has-text("Đóng")');

  step('mở tài liệu khác: hộp còn chữ cũ và chạy trên tài liệu mới');
  await wr(page, 'con mèo khác');
  await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector(D);
  expect.deepEqual([await I(page, 0).inputValue(), await I(page, 1).inputValue()], ['mèo', 'hổ']);
  await page.click(D + ' button:has-text("Thay tất cả")'); await page.waitForFunction((H) => /con hổ khác/.test(document.querySelector(H + '.body-ed').textContent), H);
  await page.click(D + ' button:has-text("Đóng")');

  step('Sheet: hộp có sẵn chữ cũ, danh sách cũ; chữ gõ ở Sheet sang được Slide');
  await page.click('.doc-tab.home'); await page.click('.launch-sheet'); await page.waitForSelector(H + '.cells');
  await page.click(H + '.cells tbody tr:nth-child(1) td:nth-of-type(1)'); await page.keyboard.type('vịt'); await page.keyboard.press('Enter');
  await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector(D);
  expect.deepEqual([await I(page, 0).inputValue(), await I(page, 1).inputValue()], ['mèo', 'hổ']);
  await I(page, 0).fill('vịt'); await I(page, 1).fill('ngan'); await page.click(D + ' button:has-text("Thay tất cả")');
  await B(page, 0).click(); await page.waitForSelector('.pm-label'); expect.deepEqual((await labels(page)).slice(0, 3), ['vịt', 'mèo', 'chó']); await page.keyboard.press('Escape');
  await page.click(D + ' button:has-text("Đóng")');
  const S = H + '.dlg:has-text("Tìm và thay thế")';
  await page.click('.doc-tab.home'); await page.click('.launch-slide'); await page.waitForSelector(H + '.slide-stage'); await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector(S);
  expect.deepEqual([await page.locator(S + ' .fr-hist input').nth(0).inputValue(), await page.locator(S + ' .fr-hist input').nth(1).inputValue()], ['vịt', 'ngan']);
  await page.click(S + ' button:has-text("Đóng")');

  step('cửa sổ mới mở sau: vẫn có chữ và danh sách');
  const p2 = await page.context().newPage(); p2.on('pageerror', (e) => { throw e; }); await p2.goto(baseURL); await wr(p2, 'cửa sổ hai');
  await p2.keyboard.press('ControlOrMeta+h'); await p2.waitForSelector(D); expect.equal(await I(p2, 0).inputValue(), 'vịt'); await p2.click(D + ' button:has-text("Đóng")');

  step('đóng hết tệp ở cửa sổ một, cửa sổ hai còn tệp: vẫn nhớ');
  await page.bringToFront(); await shut(page); await page.waitForTimeout(700);
  await wr(page, 'x'); await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector(D); expect.equal(await I(page, 0).inputValue(), 'vịt'); await page.click(D + ' button:has-text("Đóng")');

  step('đóng hết tệp ở mọi cửa sổ: quên chữ và danh sách');
  await shut(page); await p2.bringToFront(); await shut(p2); await p2.waitForTimeout(700); await page.bringToFront();
  await wr(page, 'mới'); await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector(D);
  expect.deepEqual([await I(page, 0).inputValue(), await I(page, 1).inputValue()], ['', '']);
  await B(page, 0).click(); await page.waitForSelector('.pm-label'); expect.deepEqual(await labels(page), ['Chưa tìm nội dung nào']);
};
