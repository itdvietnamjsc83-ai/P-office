/* W54: hộp Tìm và Thay thế dùng chung khi mở nhiều tệp – bấm sang tab tệp nào thì hộp (cùng chữ tìm/thay) áp dụng cho tệp đó */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL);
  step('tạo hai tài liệu Writer và một sổ Sheet, gõ chữ khác nhau');
  const typeIn = async (txt) => { await page.click('.doc-host:not([hidden]) .body-ed'); await page.keyboard.press('ControlOrMeta+End'); await page.keyboard.press('Enter'); await page.keyboard.type(txt); };
  for (const t of ['alpha beta một', 'beta beta hai']) { await page.click('.doc-tab.home'); await page.click('.launch-writer'); await page.waitForSelector('.doc-host:not([hidden]) .body-ed'); await typeIn(t); }
  await page.click('.doc-tab.home'); await page.click('.launch-sheet');
  await page.click('.doc-host:not([hidden]) .cells tbody tr:nth-child(1) td:nth-of-type(1)');
  await page.keyboard.type('beta ô'); await page.keyboard.press('Enter');
  const tabs = page.locator('.doc-tab:not(.home)');
  const dlg = '.doc-host:not([hidden]) .dlg:has-text("Tìm và Thay thế")';
  const bodyText = () => page.$eval('.doc-host:not([hidden]) .body-ed', (e) => e.textContent);

  step('mở Thay thế ở tài liệu 1, nhập "beta" → "gamma"');
  await tabs.nth(0).click();
  await page.click('.doc-host:not([hidden]) .body-ed');
  await page.keyboard.press('ControlOrMeta+h');
  await page.waitForSelector(dlg);
  const inputs = page.locator(dlg + ' input[type=text], ' + dlg + ' input:not([type])');
  await inputs.nth(0).fill('beta'); await inputs.nth(1).fill('gamma');

  step('bấm sang tài liệu 2: hộp vẫn mở với chữ cũ, Thay tất cả chỉ thay ở tài liệu 2');
  await tabs.nth(1).click();
  await page.waitForSelector(dlg);
  expect.equal(await page.locator(dlg + ' input').nth(0).inputValue(), 'beta');
  await page.click(dlg + ' button:has-text("Thay tất cả")');
  await page.waitForFunction(() => /gamma gamma hai/.test(document.querySelector('.doc-host:not([hidden]) .body-ed').textContent));
  expect.ok(!/beta/.test(await bodyText()), 'tài liệu 2 hết "beta"');
  await page.screenshot({ path: join(out, 'find-shared.png') });

  step('bấm sang sổ tính: hộp Tìm và Thay thế của Sheet mở với cùng chữ');
  await tabs.nth(2).click();
  await page.waitForSelector(dlg);
  expect.equal(await page.locator(dlg + ' input').nth(0).inputValue(), 'beta');

  step('quay lại tài liệu 1: chữ vẫn nguyên (chưa thay); đóng hộp thì sang tab khác không tự mở');
  await tabs.nth(0).click();
  await page.waitForSelector(dlg);
  expect.ok(/alpha beta một/.test(await bodyText()), 'tài liệu 1 chưa bị thay');
  await page.click(dlg + ' .dlg-x, ' + dlg + ' button:has-text("Đóng")');
  await page.waitForSelector(dlg, { state: 'detached' });
  await tabs.nth(1).click(); await page.waitForTimeout(300);
  expect.equal(await page.locator(dlg).count(), 0, 'đã đóng thì không mở lại');
};
