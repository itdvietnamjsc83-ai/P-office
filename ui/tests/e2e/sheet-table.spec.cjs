/* Sheet – Định dạng như bảng như Excel (góp ý S17 sau 1.0.2): thư viện 60 kiểu Nhạt/Trung bình/Đậm, hộp thoại Tạo bảng,
   tab ngữ cảnh Thiết kế bảng (tên bảng, tùy chọn kiểu, xem trước khi rê chuột, hàng tổng chọn hàm), tham chiếu có cấu trúc,
   đổi tên cột sửa công thức theo, Xóa trùng lặp, Chuyển thành vùng dữ liệu + hoàn tác, Enter sau chuỗi Tab, lưu XLSX. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const txt = async (a) => (await page.locator(`td[data-a="${a}"]`).innerText()).replace(/▾/g, '').trim();
  const bg = (a) => page.locator(`td[data-a="${a}"]`).evaluate((td) => getComputedStyle(td).backgroundColor);

  step('gõ bảng bằng Tab/Enter: Enter sau chuỗi Tab về cột bắt đầu ở hàng dưới (như Excel)');
  await go('H2');
  const rows = [['Tên', 'Vùng', 'Số lượng'], ['An', 'Bắc', '12'], ['Bình', 'Nam', '30'], ['Chi', 'Bắc', '7'], ['An', 'Bắc', '12'], ['Dũng', 'Trung', '25'], ['Hà', 'Nam', '18']];
  for (const r of rows) for (let i = 0; i < r.length; i++) { await page.keyboard.type(r[i]); await page.keyboard.press(i < r.length - 1 ? 'Tab' : 'Enter'); }
  expect.equal(await nb.inputValue(), 'H9', 'Enter sau Tab về cột H');

  step('Trang đầu › Định dạng như bảng: thư viện 60 kiểu → Trung bình 9 → hộp thoại Tạo bảng tự nhận vùng và tiêu đề');
  await go('I4');
  await page.click('.tabs button:text-is("Trang đầu")');
  await page.locator('.ribbon button:has-text("Định dạng như bảng"):visible').first().click();
  expect.equal(await page.locator('.pop-menu .pm-item.compact').count(), 60, '21 Nhạt + 28 Trung bình + 11 Đậm');
  await page.locator('.pop-menu .pm-item.compact[aria-label="Kiểu bảng Trung bình 9"]').click();
  expect.equal(await page.locator('.dlg input[aria-label="Vùng dữ liệu của bảng"]').inputValue(), '=$H$2:$J$8');
  expect.ok(await page.locator('.dlg input[type=checkbox]').isChecked(), 'Bảng có hàng tiêu đề');
  await page.locator('.dlg button:text-is("OK")').click();
  expect.ok(await page.locator('.tabs button:text-is("Thiết kế bảng")').count(), 'tab ngữ cảnh Thiết kế bảng');
  expect.equal(await bg('H2'), 'rgb(68, 114, 196)', 'tiêu đề nền màu nhấn 1');
  expect.equal(await page.locator('td[data-a="H2"]').evaluate((td) => getComputedStyle(td).color), 'rgb(255, 255, 255)');
  expect.equal(await page.locator('td[data-a="H2"] .flt-btn').count(), 1, 'nút lọc ở tiêu đề');
  await page.screenshot({ path: join(out, 'sheet-table.png') });

  step('Thiết kế bảng: rê chuột lên kiểu khác → xem trước trên bảng; rời → trở lại');
  await page.click('.tabs button:text-is("Thiết kế bảng")');
  await page.locator('.gal-thumbs .gal-item').nth(3).hover();
  expect.notEqual(await bg('H2'), 'rgb(68, 114, 196)', 'đang xem trước kiểu Nhạt 3');
  await page.mouse.move(700, 650);
  expect.equal(await bg('H2'), 'rgb(68, 114, 196)', 'rời thư viện: trở về kiểu đang dùng');

  step('Hàng tổng: "Tổng" + SUBTOTAL; mũi tên ▾ ở ô hàng tổng chọn hàm Trung bình');
  await page.locator('.ribbon button:has-text("Hàng tổng")').click();
  expect.equal(await txt('H9'), 'Tổng'); expect.equal(await txt('J9'), '104');
  await go('J9');
  await page.locator('td[data-a="J9"] .vd-btn').dispatchEvent('mousedown');
  await page.locator('.pop-menu button:has-text("Trung bình")').click();
  expect.ok((await txt('J9')).startsWith('17'), 'trung bình 104/6');
  await page.locator('td[data-a="J9"] .vd-btn').dispatchEvent('mousedown');
  await page.locator('.pop-menu button:has-text("Tổng")').last().click();
  expect.equal(await txt('J9'), '104');

  step('tên bảng + tham chiếu có cấu trúc; đổi tiêu đề cột thì công thức đổi theo');
  const name = page.locator('.ribbon input[aria-label="Tên bảng"]');
  expect.equal(await name.inputValue(), 'Bảng1');
  await name.fill('Doanh_so'); await name.press('Enter');
  await go('L2'); await page.keyboard.type('=SUM(Doanh_so[Số lượng])'); await page.keyboard.press('Enter');
  expect.equal(await txt('L2'), '104');
  await go('J2'); await page.keyboard.type('SL'); await page.keyboard.press('Enter');
  await go('L2');
  expect.equal(await page.locator('textarea.fx-input').inputValue(), '=SUM(Doanh_so[SL])');
  expect.equal(await txt('L2'), '104');

  step('Thiết kế bảng › Xóa trùng lặp: bỏ 1 hàng trùng, bảng co lại, hàng tổng dời lên');
  await go('I4');
  await page.click('.tabs button:text-is("Thiết kế bảng")');
  await page.locator('.ribbon button:has-text("Xóa trùng lặp")').click();
  await page.locator('.dlg button:text-is("OK")').click();
  expect.equal(await txt('H7'), 'Hà'); expect.equal(await txt('H8'), 'Tổng'); expect.equal(await txt('J8'), '92');
  expect.equal(await txt('L2'), '92', 'tham chiếu có cấu trúc theo bảng mới');

  step('Chuyển thành vùng dữ liệu: giữ màu, mất tab Thiết kế bảng; Ctrl+Z hoàn tác');
  await page.locator('.ribbon button:has-text("Chuyển thành vùng dữ liệu")').click();
  await page.locator('.dlg button:text-is("Có")').click();
  expect.equal(await page.locator('.tabs button:text-is("Thiết kế bảng")').count(), 0);
  expect.equal(await bg('H2'), 'rgb(68, 114, 196)', 'màu bảng giữ thành định dạng ô');
  await page.keyboard.press('ControlOrMeta+z');
  expect.equal(await page.locator('.tabs button:text-is("Thiết kế bảng")').count(), 1, 'hoàn tác: bảng trở lại');

  step('lưu XLSX: openpyxl đọc bảng Doanh_so, kiểu Trung bình 9, có hàng tổng');
  await page.evaluate(() => 0);
  const dlP = page.waitForEvent('download');
  await page.evaluate(() => 0);
  await page.keyboard.press('ControlOrMeta+s');
  const dl = await dlP;
  const p = join(out, 'sheet-table.xlsx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-W', 'ignore', '-c', `
import json, sys
from openpyxl import load_workbook
ws = load_workbook(sys.argv[1]).active
print(json.dumps([[t.name, t.ref, t.tableStyleInfo.name, t.totalsRowCount] for t in ws.tables.values()] + [ws['L2'].value]))
`, p]).toString());
  expect.deepEqual(info, [['Doanh_so', 'H2:J8', 'TableStyleMedium9', 1], '=SUM(Doanh_so[SL])']);
};
