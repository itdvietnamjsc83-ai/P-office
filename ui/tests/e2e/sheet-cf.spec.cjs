/* Sheet – Định dạng có điều kiện như Excel (góp ý S16 sau 1.0.2): menu con Quy tắc tô sáng ô / Quy tắc trên/dưới /
   Thanh dữ liệu / Thang màu / Bộ biểu tượng có xem trước trực tiếp khi rê chuột, hộp thoại nhanh có xem trước khi gõ,
   Quản lý quy tắc (thứ tự, Áp dụng cho), dán mang theo quy tắc, Xóa quy tắc khỏi ô đã chọn, hoàn tác, lưu XLSX. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  await go('H2');
  for (const v of [15, 80, 42, 99, 7, 63, 42, 28, 55, 91]) { await page.keyboard.type(String(v)); await page.keyboard.press('Enter'); }
  await go('H2:H11');
  await page.click('.tabs button:text-is("Trang đầu")');
  const cond = page.locator('.ribbon button:has-text("Định dạng có điều kiện"):visible').first();
  const H = (sel) => page.locator(`td[data-a^="H"]${sel}`).count();
  const menuItem = (t) => page.locator('.pop-menu button', { hasText: t }).first();

  step('Thanh dữ liệu: rê chuột lên mẫu → xem trước trên vùng chọn; rời menu → mất xem trước; bấm → áp dụng');
  await cond.click();
  await menuItem('Thanh dữ liệu').hover();
  const solidRed = page.locator('.pop-menu .pm-item.compact[aria-label="Thanh dữ liệu đỏ – tô đặc"]');
  await solidRed.waitFor();
  await solidRed.hover();
  await page.waitForTimeout(100);
  expect.equal(await H('[style*="linear-gradient"]'), 10, 'xem trước thanh dữ liệu trên 10 ô');
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape');
  await page.waitForTimeout(100);
  expect.equal(await H('[style*="linear-gradient"]'), 0, 'đóng menu thì bỏ xem trước');
  await cond.click(); await menuItem('Thanh dữ liệu').hover(); await solidRed.click();
  expect.equal(await H('[style*="linear-gradient"]'), 10, 'đã áp dụng thanh dữ liệu');

  step('Quy tắc tô sáng ô › Lớn hơn…: gợi ý = trung bình, gõ 60 xem trước ngay, OK');
  await cond.click(); await menuItem('Quy tắc tô sáng ô').hover(); await menuItem('Lớn hơn…').click();
  const val = page.locator('.dlg input[aria-label="Giá trị"]');
  expect.equal(await val.inputValue(), '52.2', 'giá trị gợi ý là trung bình vùng chọn');
  await val.fill('60');
  await page.waitForTimeout(100);
  expect.equal(await H('[style*="255, 199, 206"]'), 4, 'xem trước tô 4 ô > 60');
  await page.selectOption('.dlg select[aria-label="Định dạng"]', 'green');
  await page.click('.dlg button:text-is("OK")');
  expect.equal(await H('[style*="198, 239, 206"]'), 4, 'áp dụng nền xanh lá cho 4 ô');

  step('Quy tắc trên/dưới › 10 mục đầu… với 2 mục, định dạng tùy chỉnh chữ đậm');
  await cond.click(); await menuItem('Quy tắc trên/dưới').hover(); await menuItem('10 mục đầu…').click();
  await page.fill('.dlg input[aria-label="Số mục"]', '2');
  await page.selectOption('.dlg select[aria-label="Định dạng"]', 'custom');
  await page.locator('.dlg select[aria-label="Kiểu phông"]').selectOption('b');
  await page.locator('.dlg').last().locator('button:text-is("OK")').click();
  await page.locator('.dlg').first().locator('button:text-is("OK")').click();
  expect.equal(await H('[style*="font-weight: 700"]'), 2, 'hai giá trị lớn nhất in đậm');

  step('Quản lý quy tắc: 3 quy tắc, quy tắc mới nhất ở trên; đổi Áp dụng cho của quy tắc Lớn hơn');
  await cond.click(); await menuItem('Quản lý quy tắc…').click();
  const rows = page.locator('.cf-mrow:not(.head)');
  expect.equal(await rows.count(), 3, 'ba quy tắc');
  expect.ok((await rows.nth(0).innerText()).includes('2 đầu'), 'quy tắc vừa thêm đứng đầu');
  await rows.nth(1).locator('input[aria-label="Áp dụng cho"]').fill('=$H$2:$H$6');
  await page.click('.dlg button:text-is("OK")');
  expect.equal(await H('[style*="198, 239, 206"]'), 2, 'chỉ còn H3, H5 (trong H2:H6) tô xanh');

  step('Sao chép H2:H11 dán sang J2: quy tắc đi theo; Xóa quy tắc khỏi ô đã chọn; Ctrl+Z hoàn tác');
  await go('H2:H11'); await page.keyboard.press('ControlOrMeta+c');
  await go('J2'); await page.keyboard.press('ControlOrMeta+v');
  await page.waitForTimeout(100);
  const J = (sel) => page.locator(`td[data-a^="J"]${sel}`).count();
  expect.equal(await J('[style*="linear-gradient"]'), 10, 'thanh dữ liệu theo sang cột J');
  await go('J2:J11');
  await cond.click(); await menuItem('Xóa quy tắc').hover(); await menuItem('Xóa quy tắc khỏi ô đã chọn').click();
  expect.equal(await J('[style*="linear-gradient"]'), 0, 'đã xóa quy tắc khỏi J2:J11');
  expect.equal(await H('[style*="linear-gradient"]'), 10, 'cột H vẫn giữ quy tắc');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForTimeout(100);
  expect.equal(await J('[style*="linear-gradient"]'), 10, 'hoàn tác trả lại quy tắc');

  step('Quy tắc mới… dùng công thức =$H2>90 tô cả hàng H:J; lưu XLSX và openpyxl đọc được');
  await go('H2:J11');
  await cond.click(); await menuItem('Quy tắc mới…').click();
  await page.click('.dlg .cf-rtlist button:has-text("Dùng công thức")');
  await page.fill('.dlg input[aria-label="Công thức"]', '=$H2>90');
  await page.click('.dlg button:text-is("Định dạng…")');
  await page.click('.dlg .seg button:text-is("Tô màu")');
  await page.locator('.dlg').last().locator('.cf-palette .pm-sw').first().click();
  await page.locator('.dlg').last().locator('.cf-palette .pm-sw[title^="Vàng"]').first().click();
  await page.locator('.dlg').last().locator('button:text-is("OK")').click();
  await page.locator('.dlg').first().locator('button:text-is("OK")').click();
  expect.equal(await page.locator('td[data-a="I5"][style*="255, 255, 0"]').count(), 1, 'I5 (hàng có H5 = 99) tô vàng theo công thức');
  expect.equal(await page.locator('td[data-a="I4"][style*="255, 255, 0"]').count(), 0, 'I4 không tô');
  await page.evaluate(() => 0);
  const dlP = page.waitForEvent('download');
  await page.evaluate(() => 0);
  await page.keyboard.press('ControlOrMeta+s');
  const dl = await dlP;
  const p = join(out, 'sheet-cf.xlsx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-W', 'ignore', '-c', `
import json, sys
from openpyxl import load_workbook
ws = load_workbook(sys.argv[1]).active
print(json.dumps(sorted([[str(cf.sqref), r.type, r.priority] for cf in ws.conditional_formatting for r in cf.rules], key=lambda x: x[2])))
`, p]).toString());
  // quy tắc dán sang cột J (cắt theo vùng nguồn) đứng trước các quy tắc của cột H, quy tắc công thức mới nhất đứng đầu
  expect.deepEqual(info.map((x) => x[1]), ['expression', 'top10', 'cellIs', 'dataBar', 'top10', 'cellIs', 'dataBar'], 'bảy quy tắc theo thứ tự ưu tiên');
  expect.deepEqual(info.map((x) => x[0]), ['H2:J11', 'J2:J11', 'J2:J6', 'J2:J11', 'H2:H11', 'H2:H6', 'H2:H11'], 'vùng áp dụng (đã đổi H2:H6, dán sang J)');
};
