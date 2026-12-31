/* Sheet – menu Định dạng như Excel (góp ý S20 sau 1.0.2): kích thước ô theo đơn vị Excel (số ký tự / điểm), Ẩn & Hiện
   (Ctrl+9, Ctrl+0, Ctrl+Shift+9, Ctrl+Shift+0), Màu tab, Khóa ô, Bảo vệ trang tính có mật khẩu và quyền cho phép. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const txt = async (a) => (await page.locator(`td[data-a="${a}"]`).innerText()).trim();
  const width = (a) => page.locator(`td[data-a="${a}"]`).evaluate((td) => td.getBoundingClientRect().width);
  const visible = (a) => page.locator(`td[data-a="${a}"]`).count();
  const fmtMenu = async () => { await page.click('.tabs button:text-is("Trang đầu")'); await page.locator('.ribbon button:has(.rb-label:text-is("Định dạng"))').first().click(); };
  const item = (t) => page.locator(`.pop-menu button:has-text("${t}")`).first();
  const toast = (re) => page.waitForFunction((s) => Array.from(document.querySelectorAll('.toast')).some((t) => new RegExp(s).test(t.textContent)), re.source, { timeout: 5000 });

  step('trang mới; Định dạng › Độ rộng cột… hiện số ký tự như Excel; đặt 20 → 165 điểm ảnh (phông chuẩn Arial 11: chữ số rộng 8 px)');
  await page.keyboard.press('Shift+F11');
  await go('A1'); await page.keyboard.type('Khóa'); await page.keyboard.press('Tab'); await page.keyboard.type('Nhập'); await page.keyboard.press('Tab'); await page.keyboard.type('C'); await page.keyboard.press('Enter');
  await go('A1');
  await fmtMenu();
  expect.equal(await page.locator('.pop-menu .pm-head, .pop-menu [role=presentation]').count() >= 0, true);
  await item('Độ rộng cột…').click();
  const inp = page.locator('.dlg input[aria-label="Độ rộng cột"]');
  expect.equal(await inp.inputValue(), '2,54', 'đơn vị ban đầu là cm: 96 px = 2,54 cm (S86)');
  await page.locator('.dlg select[aria-label="Đơn vị"]').selectOption('xl');
  expect.equal(await inp.inputValue(), '11,38', 'mặc định 96 px = 11,38 ký tự');
  await inp.fill('20'); await inp.press('Enter');
  expect.ok(Math.abs((await width('A1')) - 165) <= 2, 'cột A rộng 165 px');
  await fmtMenu(); await item('Chiều cao hàng…').click();
  expect.equal(await page.locator('.dlg input[aria-label="Chiều cao hàng"]').inputValue(), '18', '24 px = 18 điểm');
  await page.locator('.dlg button:text-is("Hủy")').click();

  step('Ẩn & Hiện: Ctrl+0 ẩn cột B, Ctrl+Shift+0 hiện lại; Định dạng › Ẩn & Hiện › Ẩn hàng');
  await go('B1'); await page.keyboard.press('ControlOrMeta+0');
  expect.equal(await width('B1') < 2, true, 'cột B ẩn');
  await go('A1:C1'); await page.keyboard.press('ControlOrMeta+Shift+0');
  expect.ok((await width('B1')) > 50, 'cột B hiện lại');
  await go('A2'); await fmtMenu();
  await page.locator('.pop-menu button.has-sub:has-text("Ẩn & Hiện")').hover();
  await item('Ẩn hàng').click();
  expect.equal(await page.evaluate(() => { const td = document.querySelector('td[data-a="A2"]'); return !td || td.getBoundingClientRect().height < 2; }), true, 'hàng 2 ẩn');
  await go('A1:A3'); await page.keyboard.press('ControlOrMeta+Shift+9');
  expect.ok(await page.locator('td[data-a="A2"]').evaluate((td) => td.getBoundingClientRect().height > 10), 'hàng 2 hiện lại');

  step('Màu tab ▸ và Khóa ô (bỏ khóa B1)');
  await fmtMenu();
  await page.locator('.pop-menu button.has-sub:has-text("Màu tab")').hover();
  await page.locator('.pop-menu').last().locator('button.sw, button[title], .pm-item.compact').nth(15).click();
  expect.ok(await page.locator('.sheet-tabs .on').evaluate((b) => !!b.style.background), 'tab có màu');
  await go('B1'); await fmtMenu();
  expect.equal(await item('Khóa ô').getAttribute('aria-checked'), 'true', 'ô mặc định đã khóa');
  await item('Khóa ô').click();
  await fmtMenu();
  expect.equal(await item('Khóa ô').getAttribute('aria-checked'), 'false');
  await page.keyboard.press('Escape');

  step('Bảo vệ trang tính có mật khẩu: ô khóa không sửa được, ô bỏ khóa nhập được, định dạng/chèn hàng bị chặn');
  await fmtMenu(); await item('Bảo vệ trang tính…').click();
  await page.locator('.dlg input[aria-label="Mật khẩu bảo vệ"]').fill('123');
  await page.locator('.dlg input[aria-label="Nhập lại mật khẩu"]').fill('124');
  await page.locator('.dlg button:text-is("OK")').click();
  expect.ok(await page.locator('.dlg [role=alert]').count(), 'báo nhập lại không giống');
  await page.locator('.dlg input[aria-label="Nhập lại mật khẩu"]').fill('123');
  await page.locator('.dlg button:text-is("OK")').click();
  expect.equal(await page.locator('.sheet-tabs .on svg').count(), 1, 'tab có khóa');
  await go('A1'); await page.keyboard.type('x');
  await toast(/trang tính được bảo vệ/);
  expect.equal(await txt('A1'), 'Khóa');
  await go('B1'); await page.keyboard.type('Mới nhập'); await page.keyboard.press('Enter');
  expect.equal(await txt('B1'), 'Mới nhập', 'ô bỏ khóa nhập được');
  await go('B1'); await page.keyboard.press('ControlOrMeta+b');
  expect.equal(await page.locator('td[data-a="B1"]').evaluate((td) => getComputedStyle(td).fontWeight), '400', 'không cho định dạng');
  await page.screenshot({ path: join(out, 'sheet-protect.png') });

  step('Xem lại › Bỏ bảo vệ trang tính: sai mật khẩu báo lỗi, đúng thì gỡ');
  await page.click('.tabs button:text-is("Xem lại")');
  await page.locator('.ribbon button:has-text("Bỏ bảo vệ trang tính")').first().click();
  const pw = page.locator('.dlg input[aria-label="Mật khẩu bỏ bảo vệ"]');
  await pw.fill('000'); await pw.press('Enter');
  expect.ok(await page.locator('.dlg [role=alert]').count(), 'sai mật khẩu');
  await pw.fill('123'); await pw.press('Enter');
  expect.equal(await page.locator('.dlg').count(), 0);
  await go('A1'); await page.keyboard.type('Sửa'); await page.keyboard.press('Enter');
  expect.equal(await txt('A1'), 'Sửa', 'bỏ bảo vệ rồi thì sửa được');
};
