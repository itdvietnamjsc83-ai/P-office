/* Nhiều tệp trong một cửa sổ: tạo Writer/Sheet/Slide, chuyển tab, đóng tab có thay đổi (hỏi xác nhận) */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL);
  step('tạo 3 tệp mới từ Trang chủ');
  for (const app of ['writer', 'sheet', 'slide']) { await page.click('.doc-tab.home'); await page.click(`.launch-${app}`); }
  const names = async () => page.$$eval('.doc-tab:not(.home) .dt-name', (e) => e.map((x) => x.textContent.trim()));
  expect.equal((await names()).length, 3);
  expect.ok(/P\.Office Slide/.test(await page.title()), 'tiêu đề cửa sổ: ' + (await page.title()));
  step('Ctrl+Tab vòng quanh (Slide → Trang chủ → Writer), Ctrl+Shift+Tab lùi');
  await page.keyboard.press('ControlOrMeta+Tab');
  expect.ok(await page.$('.doc-tab.home.on'), 'sau Slide phải vòng về Trang chủ');
  await page.keyboard.press('ControlOrMeta+Tab');
  expect.ok(/Writer/.test(await page.title()), 'tiêu đề: ' + (await page.title()));
  await page.keyboard.press('ControlOrMeta+Shift+Tab'); await page.keyboard.press('ControlOrMeta+Shift+Tab');
  expect.ok(/Slide/.test(await page.title()), 'tiêu đề: ' + (await page.title()));
  step('sửa trong Sheet → tab có dấu •; đóng tab hỏi xác nhận; Hủy giữ lại, Đồng ý đóng');
  await page.click('.doc-tab:has-text(".xlsx")');
  await page.click('.cells tbody tr:nth-child(1) td:nth-of-type(1)');
  await page.keyboard.type('abc'); await page.keyboard.press('Enter');
  await page.waitForSelector('.doc-tab.on:has-text("•")');
  await page.keyboard.press('ControlOrMeta+w');
  await page.waitForSelector('.dlg:has-text("Bạn có muốn lưu")');
  await page.click('.dlg button:has-text("Hủy")');
  await page.waitForTimeout(200);
  expect.equal((await names()).length, 3, 'Hủy phải giữ lại tab');
  await page.keyboard.press('ControlOrMeta+w');
  await page.waitForSelector('.dlg:has-text("Bạn có muốn lưu")');
  await page.click('.dlg button:has-text("Không lưu")');
  await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 2);
  step('menu + của thanh tab mở Sheet mới; chuột giữa đóng tab');
  await page.click('.doc-add');
  await page.click('.pm-item:has-text("Bảng tính")');
  expect.equal((await names()).length, 3);
  await page.click('.doc-tab.on', { button: 'middle' });
  await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 2);
  await page.screenshot({ path: join(out, 'doc-tabs.png') });
};
