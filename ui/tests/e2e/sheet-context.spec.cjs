/* Sheet – vận hành đủ ngữ cảnh như Excel (góp ý chung 5/6 sau 1.0.2):
   ô hiện hành là ô NEO của vùng chọn; Ô tên hiện ô hiện hành; Enter/Tab đi vòng trong vùng chọn;
   mũi tên đi từ ô hiện hành, Shift+mũi tên dời đầu kia; nút Viền ô nhớ lệnh dùng lần cuối. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const fx = page.locator('textarea.fx-input:visible').last();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const td = (a) => page.locator(`td[data-a="${a}"]`);
  const type = async (a, v) => { await go(a); await page.keyboard.type(v); await page.keyboard.press('Enter'); };
  const cur = () => page.locator('.cells td.focus').first().getAttribute('data-a');
  const css = (a, p) => td(a).evaluate((el, q) => getComputedStyle(el)[q], p);
  const sel = async () => (await page.locator('.cells td.sel').evaluateAll((els) => els.map((e) => e.dataset.a))).sort().join(',');

  step('kéo chuột từ C3 tới E5: ô hiện hành là C3 (ô bắt đầu kéo), Ô tên hiện C3, thanh công thức là nội dung C3');
  await page.keyboard.press('Shift+F11');
  await type('C3', 'goc'); await type('E5', 'cuoi');
  const a = await td('C3').boundingBox(), b = await td('E5').boundingBox();
  await page.mouse.move(a.x + 5, a.y + 5); await page.mouse.down();
  await page.mouse.move(b.x + 5, b.y + 5, { steps: 5 }); await page.mouse.up();
  expect.equal(await cur(), 'C3');
  expect.equal(await nb.inputValue(), 'C3');
  expect.equal(await fx.inputValue(), 'goc');

  step('Enter đi xuống trong vùng chọn rồi sang cột kế, cuối vùng quay về đầu; Shift+Enter đi ngược; vùng chọn giữ nguyên');
  const before = await sel();
  await page.keyboard.press('Enter'); expect.equal(await cur(), 'C4');
  await page.keyboard.press('Enter'); expect.equal(await cur(), 'C5');
  await page.keyboard.press('Enter'); expect.equal(await cur(), 'D3');
  expect.equal(await sel(), before, 'vùng chọn không đổi');
  await page.keyboard.press('Shift+Enter'); expect.equal(await cur(), 'C5');
  for (let i = 0; i < 6; i++) await page.keyboard.press('Enter');
  expect.equal(await cur(), 'E5');
  await page.keyboard.press('Enter'); expect.equal(await cur(), 'C3', 'quay vòng về đầu vùng');

  step('Tab đi sang phải rồi xuống hàng kế; gõ số rồi Tab ghi vào ô hiện hành và vẫn ở trong vùng');
  await page.keyboard.press('Tab'); expect.equal(await cur(), 'D3');
  await page.keyboard.type('7'); await page.keyboard.press('Tab');
  expect.equal(await td('D3').textContent(), '7');
  expect.equal(await cur(), 'E3');
  await page.keyboard.press('Tab'); expect.equal(await cur(), 'C4');
  expect.equal(await sel(), before);

  step('mũi tên (không Shift) đi từ ô hiện hành và bỏ vùng chọn; Shift+mũi tên dời đầu kia của vùng, ô hiện hành giữ nguyên');
  await page.keyboard.press('ArrowRight'); expect.equal(await cur(), 'D4');
  expect.equal(await sel(), 'D4', 'chỉ còn một ô');
  await page.keyboard.press('Shift+ArrowDown'); await page.keyboard.press('Shift+ArrowRight');
  expect.equal(await cur(), 'D4'); expect.equal(await sel(), 'D4,D5,E4,E5');
  await page.keyboard.press('Shift+ArrowUp'); await page.keyboard.press('Shift+ArrowUp');
  expect.equal(await sel(), 'D3,D4,E3,E4', 'Shift+lên vượt qua ô neo thì vùng lật lên trên');
  expect.equal(await cur(), 'D4');

  step('Backspace xóa ô hiện hành và vào chế độ sửa (Esc trả lại); Shift+Backspace thu vùng chọn về ô hiện hành; Delete xóa cả vùng');
  await go('C3:E5');
  expect.equal(await cur(), 'C3');
  await page.keyboard.press('Backspace');
  expect.equal(await page.locator('.cells textarea.cell-input').count(), 1, 'đang sửa ô');
  expect.equal(await fx.inputValue(), '');
  await page.keyboard.press('Escape');
  expect.equal(await td('C3').textContent(), 'goc', 'Esc trả lại nội dung');
  await page.keyboard.press('Shift+Backspace');
  expect.equal(await sel(), 'C3', 'chỉ còn ô hiện hành');
  expect.equal(await cur(), 'C3');

  step('nút Viền ô nhớ lệnh dùng lần cuối: chọn Viền ngoài trong menu, sang ô khác bấm nút → áp Viền ngoài');
  await go('G2');
  await page.click('.ribbon button.rb-caret[title="Viền ô – tùy chọn"]');
  await page.locator('.pop-menu .pm-item').filter({ hasText: /^Viền ngoài/ }).first().click();
  await go('G6');
  const main = page.locator('.ribbon button[title^="Viền ô: "]').first();
  expect.equal(await main.getAttribute('title'), 'Viền ô: Viền ngoài');
  await main.click();
  const bc = (x, p) => td(x).evaluate((el, q) => getComputedStyle(el)[q], p);
  expect.equal(await bc('G6', 'borderTopColor'), 'rgb(17, 17, 17)');
  expect.equal(await bc('G6', 'borderBottomColor'), 'rgb(17, 17, 17)');

  step('phím tắt ngữ cảnh: Ctrl+A chọn vùng dữ liệu rồi cả trang; Ctrl+Shift+8 vùng hiện hành; Ctrl+Shift+L bật/tắt Lọc; Ctrl+\' chép công thức ô trên; Ctrl+Shift+; giờ; Shift+F2 ghi chú; Ctrl+F3 Quản lý tên');
  await type('J2', 'Ten'); await type('K2', 'SL'); await type('J3', 'a'); await type('K3', '1'); await type('J4', 'b'); await type('K4', '2');
  await type('K5', '=SUM(K3:K4)');
  await go('J3'); await page.keyboard.press('Control+a');
  expect.equal(await sel(), 'J2,J3,J4,J5,K2,K3,K4,K5', 'lần 1: vùng dữ liệu');
  expect.equal(await cur(), 'J3', 'ô hiện hành giữ nguyên');
  await page.keyboard.press('Control+a');
  expect.ok((await page.locator('.cells td.sel').count()) > 100, 'lần 2: cả trang');
  await go('K3'); await page.keyboard.press('Control+Shift+Digit8');
  expect.equal(await sel(), 'J2,J3,J4,J5,K2,K3,K4,K5');
  await go('J3'); await page.keyboard.press('Control+Shift+KeyL');
  expect.equal(await page.locator('.cells .flt-btn').count(), 2, 'Lọc bật: nút lọc ở 2 tiêu đề');
  await page.keyboard.press('Control+Shift+KeyL');
  expect.equal(await page.locator('.cells .flt-btn').count(), 0, 'Lọc tắt');
  await go('K6'); await page.keyboard.press("Control+'"); await page.keyboard.press('Enter');
  await go('K6'); expect.equal(await fx.inputValue(), '=SUM(K3:K4)', 'chép nguyên văn công thức ô trên');
  await go('L3'); await page.keyboard.press('Control+Shift+Semicolon');
  expect.ok(/^\d{1,2}:\d{2}$/.test(await td('L3').textContent()), 'giờ hiện tại');
  expect.equal(await css('L3', 'textAlign'), 'right', 'giờ là số');
  await page.keyboard.press('Shift+F2');
  expect.ok((await page.locator('.dlg').first().textContent()).includes('Ghi chú ô L3'));
  await page.keyboard.press('Escape');
  await page.locator('.cells').click({ position: { x: 5, y: 5 } }).catch(() => {});
  await go('L3'); await page.keyboard.press('Control+F3');
  expect.ok((await page.locator('.dlg').first().textContent()).includes('Quản lý tên'));
  await page.keyboard.press('Escape');
};
