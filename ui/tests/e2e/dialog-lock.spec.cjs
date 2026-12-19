/* Góp ý 10:07 19/12/2026: hộp thoại hiện ra thì khóa văn bản phía sau; ô nhập số bấm tăng/giảm, phím mũi tên dùng liên tục
   được (WebKit/macOS bấm nút tăng/giảm không giữ tiêu điểm trong ô → lần sau phím rơi xuống tài liệu). Áp cho mọi hộp thoại chặn. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.click('.body-ed');
  await page.keyboard.type('Chữ mẫu');
  const txt = () => page.$eval('.body-ed', (e) => e.textContent);
  const before = await txt();

  step('Trang đầu › Đoạn văn: mở hộp thoại, tiêu điểm vào ô "Trước (pt)", ArrowUp 3 lần → 18');
  await page.click('nav.tabs button.tab:text-is("Trang đầu")');
  await page.click('.ribbon .rb-launch[title="Mở hộp thoại Đoạn văn"]');
  const dlg = '.dlg[aria-label="Đoạn văn"]';
  await page.waitForSelector(dlg);
  const inp = page.locator(`${dlg} label.field:has-text("Trước (pt)") input`);
  await inp.fill('0');
  for (let i = 0; i < 3; i++) await page.keyboard.press('ArrowUp');
  expect.equal(await inp.inputValue(), '18', 'tăng liên tục bằng phím');

  step('Tiêu điểm bị kéo xuống trang tài liệu (như WebKit) → quay về hộp thoại; gõ phím không vào văn bản');
  await page.evaluate(() => (document.querySelector('.body-ed')).focus());
  await page.waitForTimeout(50);
  expect.ok(await page.evaluate((d) => document.querySelector(d).contains(document.activeElement), dlg), 'tiêu điểm vẫn trong hộp thoại');
  await page.evaluate(() => document.body.focus());
  await page.keyboard.type('xyz');
  await page.keyboard.press('Backspace');
  expect.equal(await txt(), before, 'văn bản không đổi khi hộp thoại đang mở');
  expect.ok(await page.evaluate((d) => document.querySelector(d).contains(document.activeElement), dlg), 'phím đưa tiêu điểm về ô đang sửa trong hộp');
  await inp.fill('12');
  await page.keyboard.press('ArrowUp'); await page.keyboard.press('ArrowUp');
  expect.equal(await inp.inputValue(), '24', 'ô số vẫn dùng liên tục');

  step('Hủy → hộp đóng, gõ tiếp vào văn bản bình thường');
  await page.click(`${dlg} .dlg-foot button:text-is("Hủy")`);
  await page.waitForSelector(dlg, { state: 'detached' });
  await page.click('.body-ed');
  await page.keyboard.press('End');
  await page.keyboard.type('!');
  expect.ok((await txt()).includes('!'), 'gõ được sau khi đóng hộp');
};
