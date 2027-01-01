/* Tách tab ra cửa sổ riêng (góp ý chạy thử 1.0.0: cửa sổ mới trống và treo): nội dung hiện tại – kể cả thay đổi chưa lưu – chuyển sang cửa sổ mới, tab cũ đóng không hỏi */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL);
  step('mở Writer và Sheet trong cùng cửa sổ, sửa Writer (chưa lưu)');
  await page.click('.launch-writer'); await page.waitForSelector('.body-ed');
  await page.click('.doc-tab.home'); await page.click('.launch-sheet'); await page.waitForSelector('.cells');
  await page.click('.doc-tab:has-text(".docx")');
  await page.click('.doc-host:not([hidden]) .body-ed');
  await page.keyboard.type('Nội dung chuyển sang cửa sổ mới 12345');
  await page.waitForSelector('.doc-tab.on:has-text("•")');
  step('chuột phải tab Writer › Mở trong cửa sổ riêng');
  await page.click('.doc-tab.on', { button: 'right' });
  const [win] = await Promise.all([page.context().waitForEvent('page'), page.click('.pop-menu .pm-item:has-text("Mở trong cửa sổ riêng")')]);
  await win.waitForSelector('.body-ed', { timeout: 15000 });
  await win.waitForFunction(() => /Nội dung chuyển sang cửa sổ mới 12345/.test(document.querySelector('.body-ed')?.textContent || ''), null, { timeout: 15000 });
  expect.ok(await win.$('.doc-tab.on:has-text("•")'), 'cửa sổ mới giữ trạng thái chưa lưu');
  step('cửa sổ cũ: tab Writer đã đóng, không có hộp thoại hỏi lưu, Sheet vẫn còn');
  await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 1);
  expect.ok(!(await page.$('.dlg')), 'không hỏi lưu khi tách');
  expect.ok(await page.$('.doc-tab:has-text(".xlsx")'), 'tab Sheet còn lại');
  await win.close();
};
