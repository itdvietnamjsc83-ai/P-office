const cellLine = require('./lib/cell-line.cjs');
/* Sheet – Kiểu ô như Excel (góp ý S21 sau 1.0.2): thư viện theo nhóm, rê chuột xem trước trên vùng chọn, bấm áp dụng,
   chuột phải trên kiểu (Áp dụng, Sửa kiểu…, Nhân bản kiểu…, Xóa kiểu), Kiểu ô mới… theo ví dụ (Alt+'), Hoàn tác. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const css = (a, prop) => page.locator(`td[data-a="${a}"]`).evaluate((td, p) => getComputedStyle(td)[p], prop);
  const gallery = async () => { await page.click('.tabs button:text-is("Trang đầu")'); await page.locator('.ribbon button:has(.rb-label:text-is("Kiểu ô"))').first().click(); await page.waitForSelector('.pop-menu .cs-tile'); };
  const tile = (name) => page.locator(`.pop-menu button.compact[aria-label="${name}"]`).first();
  const item = (t) => page.locator(`.pop-menu button:has-text("${t}")`).last();
  const GOOD = 'rgb(198, 239, 206)';

  step('trang mới; mở Kiểu ô: đủ các nhóm như Excel');
  await page.keyboard.press('Shift+F11');
  await go('A1'); await page.keyboard.type('Doanh thu'); await page.keyboard.press('Enter'); await page.keyboard.type('Chi phi'); await page.keyboard.press('Enter'); await page.keyboard.type('Tong'); await page.keyboard.press('Enter');
  await go('A1:A2');
  await gallery();
  const heads = await page.locator('.pop-menu .pm-head').allTextContents();
  expect.deepEqual(heads, ['Tốt, xấu và trung tính', 'Dữ liệu và mô hình', 'Tiêu đề và đề mục', 'Kiểu ô theo màu chủ đề', 'Định dạng số']);
  expect.equal(await page.locator('.pop-menu .cs-tile').count(), 47, '47 kiểu dựng sẵn như Excel');
  expect.equal(await tile('Bình thường').getAttribute('aria-checked'), 'true', 'ô đang ở kiểu Bình thường');

  step('rê chuột lên "Tốt" → xem trước trên vùng chọn; rời chuột → trả lại; bấm → áp dụng');
  await tile('Tốt').hover();
  expect.equal(await css('A1', 'backgroundColor'), GOOD, 'A1 xem trước nền Tốt');
  expect.equal(await css('A2', 'color'), 'rgb(0, 97, 0)', 'A2 xem trước chữ Tốt');
  expect.ok((await css('A3', 'backgroundColor')) !== GOOD, 'A3 ngoài vùng chọn không đổi');
  await tile('Xấu').hover();
  expect.equal(await css('A1', 'backgroundColor'), 'rgb(255, 199, 206)', 'chuyển sang xem trước Xấu');
  await tile('Tốt').click();
  expect.equal(await css('A1', 'backgroundColor'), GOOD);
  expect.equal(await page.locator('.pop-menu').count(), 0, 'menu đóng sau khi chọn');
  await gallery();
  expect.equal(await tile('Tốt').getAttribute('aria-checked'), 'true', 'kiểu hiện hành được đánh dấu');
  await page.keyboard.press('Escape');

  step('Đề mục 1: chữ 15 pt đậm, viền dưới màu nhấn 1; Ctrl+Z hoàn tác');
  await go('A3'); await gallery(); await tile('Đề mục 1').click();
  expect.equal(await css('A3', 'fontWeight'), '700');
  expect.equal((await cellLine(page, 'A3', 'bottom')).color, 'rgb(68, 114, 196)', 'viền dưới màu nhấn 1');
  await page.keyboard.press('ControlOrMeta+z');
  expect.ok((await css('A3', 'fontWeight')) !== '700', 'hoàn tác bỏ kiểu');

  step('chuột phải trên "Tốt" › Sửa kiểu… › Định dạng… › Tô màu: ô đang dùng kiểu đổi theo');
  await gallery();
  await tile('Tốt').click({ button: 'right' });
  await item('Sửa kiểu…').click();
  const nameBox = page.locator('.dlg input[aria-label="Tên kiểu"]');
  expect.equal(await nameBox.inputValue(), 'Tốt');
  expect.equal(await nameBox.getAttribute('readonly'), '', 'tên kiểu dựng sẵn không đổi được');
  expect.ok(await page.locator('.dlg legend:text-is("Kiểu bao gồm")').count(), 'nhóm Kiểu bao gồm');
  await page.locator('.dlg button:text-is("Định dạng…")').click();
  await page.locator('.dlg').last().locator('.seg button:text-is("Tô màu")').click();
  await page.locator('.dlg').last().locator('.fc-pal button').nth(3).click();
  await page.locator('.dlg').last().locator('button:text-is("OK")').click();
  await page.locator('.dlg button:text-is("OK")').click();
  const newFill = await css('A1', 'backgroundColor');
  expect.ok(newFill !== GOOD, 'A1 đổi theo kiểu đã sửa: ' + newFill);
  expect.equal(await css('A2', 'backgroundColor'), newFill, 'A2 cũng đổi');

  step("Kiểu ô mới… theo ví dụ (Alt+'): tên trùng báo lỗi; kiểu mới vào nhóm Tùy chỉnh");
  await go('C1'); await page.keyboard.type('Mau'); await page.keyboard.press('Enter');
  await go('C1'); await page.keyboard.press('ControlOrMeta+b');
  await page.keyboard.press("Alt+'");
  expect.equal(await nameBox.inputValue(), 'Kiểu 1');
  expect.ok(await page.locator('.dlg legend:text-is("Kiểu bao gồm (theo ví dụ)")').count());
  expect.ok((await page.locator('.dlg .cs-inc:has-text("Phông")').innerText()).includes('Đậm'), 'mô tả Phông có Đậm');
  await nameBox.fill('Tốt'); await page.locator('.dlg button:text-is("OK")').click();
  expect.ok(await page.locator('.dlg [role=alert]').count(), 'tên trùng kiểu dựng sẵn');
  await nameBox.fill('Nổi bật'); await page.locator('.dlg button:text-is("OK")').click();
  expect.equal(await page.locator('.dlg').count(), 0);
  await gallery();
  expect.equal((await page.locator('.pop-menu .pm-head').first().textContent()).trim(), 'Tùy chỉnh');
  expect.equal(await tile('Nổi bật').getAttribute('aria-checked'), 'true', 'ô mẫu mang kiểu mới');
  await page.keyboard.press('Escape');
  await go('B2'); await page.keyboard.type('x'); await page.keyboard.press('Enter');
  await go('B2'); await gallery(); await tile('Nổi bật').click();
  expect.equal(await css('B2', 'fontWeight'), '700', 'B2 áp kiểu tùy chỉnh');

  step('Nhân bản kiểu… và Xóa kiểu: ô dùng kiểu đã xóa trở về Bình thường');
  await gallery(); await tile('Nổi bật').click({ button: 'right' });
  await item('Nhân bản kiểu…').click();
  expect.equal(await nameBox.inputValue(), 'Nổi bật 1');
  await page.locator('.dlg button:text-is("OK")').click();
  await gallery();
  expect.equal(await page.locator('.pop-menu .cs-tile').count(), 49, 'thêm 2 kiểu tùy chỉnh');
  await tile('Nổi bật').click({ button: 'right' });
  expect.equal(await item('Xóa kiểu').isDisabled(), false);
  await item('Xóa kiểu').click();
  expect.ok((await css('B2', 'fontWeight')) !== '700', 'B2 trở về Bình thường');
  await gallery(); await tile('Tốt').click({ button: 'right' });
  expect.equal(await item('Xóa kiểu').isDisabled(), true, 'kiểu dựng sẵn không xóa được');
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape');
};
