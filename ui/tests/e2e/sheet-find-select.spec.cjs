/* Sheet – Tìm và chọn như Excel (góp ý S22 sau 1.0.2): Tìm và Thay thế không chặn (Ctrl+F, Ctrl+H, Tìm tất cả, Ctrl+A chọn hết,
   Tìm trong Giá trị, Thay tất cả + Hoàn tác, Shift+F4), Đi tới (F5, lịch sử quay lại), Đi tới đặc biệt, các lệnh chọn nhanh,
   Ngăn Chọn (ẩn/hiện, đổi tên), Đi tới đặc biệt › Đối tượng, Chọn đối tượng (kéo khung). */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, fixtures }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first();
  const vis = (sel) => page.locator(sel + ':visible');
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const focusAddr = () => page.locator('.cells td.focus').first().getAttribute('data-a');
  const txt = async (a) => (await page.locator(`td[data-a="${a}"]`).first().innerText()).trim();
  const dlg = page.locator('.dlg[aria-label="Tìm và Thay thế"]');
  const findMenu = async (label) => { await page.locator('.tabs button:text-is("Trang đầu"):visible').click(); await page.locator('.ribbon button:has(.rb-label:text-is("Tìm & Chọn")):visible').first().click(); await page.locator(`.pop-menu button:has-text("${label}")`).first().click(); };
  const badge = () => page.locator('.st-badge:has-text("Đã chọn")').count();

  step('dữ liệu mẫu; Ctrl+F mở hộp Tìm (không chặn), Enter tìm tiếp và quay vòng');
  await page.keyboard.press('Shift+F11');
  await go('A1');
  for (const v of ['tao', 'le', 'tao xanh', '=A1&"!"', 'cam']) { await page.keyboard.type(v); await page.keyboard.press('Enter'); }
  await go('B1'); await page.keyboard.type('5'); await page.keyboard.press('Enter'); await page.keyboard.type('7'); await page.keyboard.press('Enter');
  await go('A1');
  await page.locator('.grid:visible').first().focus();
  await page.keyboard.press('ControlOrMeta+f');
  await dlg.waitFor();
  await page.locator('#fr-what').fill('tao');
  await page.locator('#fr-what').press('Enter');
  expect.equal(await focusAddr(), 'A3', 'tìm tiếp sau A1 → A3');
  await page.locator('#fr-what').press('Enter');
  expect.equal(await focusAddr(), 'A1', 'quay vòng về A1');
  await page.locator('#fr-what').press('Shift+Enter');
  expect.equal(await focusAddr(), 'A3', 'Shift+Enter tìm ngược');

  step('hộp không chặn: bấm ô trên trang khi hộp vẫn mở');
  await page.locator('td[data-a="C2"]').click();
  expect.equal(await dlg.count(), 1, 'hộp Tìm vẫn mở');
  expect.equal(await focusAddr(), 'C2');

  step('Tìm tất cả → danh sách; Ctrl+A chọn hết ô tìm thấy; Tìm trong Giá trị thấy cả kết quả công thức');
  await dlg.locator('button:text-is("Tìm tất cả")').click();
  expect.equal(await dlg.locator('.fr-list tbody tr').count(), 2);
  await dlg.locator('.fr-list').focus(); await page.keyboard.press('ControlOrMeta+a');
  expect.ok(await badge(), 'đã chọn 2 ô tìm thấy');
  await dlg.locator('button:has-text("Tùy chọn >>")').click();
  await dlg.locator('select[aria-label="Tìm trong"]').selectOption('values');
  await dlg.locator('button:text-is("Tìm tất cả")').click();
  expect.equal(await dlg.locator('.fr-list tbody tr').count(), 3, 'A4 hiện "tao!"');
  await dlg.locator('input[type=checkbox]').nth(1).check(); // khớp toàn bộ nội dung ô
  await dlg.locator('button:text-is("Tìm tất cả")').click();
  expect.equal(await dlg.locator('.fr-list tbody tr').count(), 1, 'khớp toàn bộ ô chỉ còn A1');
  await dlg.locator('input[type=checkbox]').nth(1).uncheck();

  step('Thay thế: Thay tất cả → báo số ô; công thức phụ thuộc đổi theo; Ctrl+Z hoàn tác');
  await dlg.locator('.fr-tabs button:text-is("Thay thế")').click();
  await page.locator('#fr-repl').fill('TAO');
  await dlg.locator('button:text-is("Thay tất cả")').click();
  expect.ok((await dlg.innerText()).includes('Đã thay 2 ô'), 'báo đã thay 2 ô');
  expect.equal(await txt('A1'), 'TAO');
  expect.equal(await txt('A4'), 'TAO!');
  await dlg.locator('button:text-is("Đóng")').click();
  await page.locator('.grid:visible').first().focus();
  await page.keyboard.press('ControlOrMeta+z');
  expect.equal(await txt('A1'), 'tao', 'hoàn tác Thay tất cả');

  step('Shift+F4 lặp lần tìm trước khi đã đóng hộp');
  await go('A1'); await page.locator('.grid:visible').first().focus();
  await page.keyboard.press('Shift+F4');
  expect.equal(await focusAddr(), 'A3');

  step('F5 Đi tới: vùng C3:D4, rồi F5 + Enter quay lại chỗ cũ');
  await page.keyboard.press('F5');
  await page.locator('.dlg input[aria-label="Tham chiếu"]').fill('C3:D4');
  await page.locator('.dlg input[aria-label="Tham chiếu"]').press('Enter');
  expect.equal(await focusAddr(), 'C3');
  expect.equal(await page.locator('td.sel[data-a="D4"]').count(), 1, 'D4 trong vùng chọn');
  await page.keyboard.press('F5');
  expect.ok((await page.locator('.goto-list').innerText()).includes('$A$3'), 'lịch sử có chỗ vừa rời');
  await page.locator('.dlg input[aria-label="Tham chiếu"]').press('Enter');
  expect.equal(await focusAddr(), 'A3', 'quay lại A3');
  await page.keyboard.press('F5');
  await page.locator('.dlg input[aria-label="Tham chiếu"]').fill('khong co');
  await page.locator('.dlg button:text-is("OK")').click();
  expect.ok(await page.locator('.dlg [role=alert]').count(), 'báo tham chiếu không hợp lệ');
  await page.locator('.dlg button:text-is("Đặc biệt…")').click();

  step('Đi tới đặc biệt: Hằng số chỉ Số → B1, B2; lệnh nhanh Công thức → A4');
  await page.locator('.dlg label:has-text("Hằng số") input').check();
  await page.locator('.dlg label.sub:has-text("Chữ") input').uncheck();
  await page.locator('.dlg label.sub:has-text("Logic") input').uncheck();
  await page.locator('.dlg label.sub:has-text("Lỗi") input').uncheck();
  await page.locator('.dlg button:text-is("OK")').click();
  expect.equal(await page.locator('td.gs-mark').count(), 2, 'B1, B2');
  expect.equal(await focusAddr(), 'B1');
  await go('A1');
  await findMenu('Công thức');
  expect.equal(await focusAddr(), 'A4', 'ô công thức duy nhất');
  await findMenu('Hằng số');
  expect.equal(await page.locator('td.gs-mark').count(), 6, '6 ô hằng số');

  step('tệp có ảnh + biểu đồ: Ngăn Chọn ẩn/hiện, đổi tên; Đối tượng; Chọn đối tượng kéo khung');
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.keyboard.press('ControlOrMeta+o')]);
  await chooser.setFiles(join(fixtures, 'sample2.xlsx'));
  await page.waitForSelector('.doc-tab:has-text("sample2.xlsx")');
  await page.waitForSelector('.sheet-scroll.main .sh-pic img', { timeout: 10000 });
  await page.locator('.tabs button:text-is("Xem"):visible').click(); await page.locator('.ribbon button:has-text("Chia"):visible').first().click();
  await page.waitForSelector('.split-wrap', { state: 'detached' });
  await page.keyboard.press('Alt+F10');
  const pane = page.locator('aside[aria-label="Ngăn Chọn"]');
  if (!(await pane.count())) await findMenu('Ngăn Chọn…');
  await pane.waitFor();
  const n = await pane.locator('.sel-item').count();
  expect.ok(n >= 2, 'ngăn liệt kê ảnh + biểu đồ: ' + n);
  const pics0 = await page.locator('.sh-pic:visible, .sh-chart:visible').count();
  await pane.locator('.sel-item button[aria-label^="Ẩn"]').first().click();
  expect.equal(await page.locator('.sh-pic:visible, .sh-chart:visible').count(), pics0 - 1, 'ẩn một đối tượng');
  await pane.locator('button:text-is("Hiện tất cả")').click();
  expect.equal(await page.locator('.sh-pic:visible, .sh-chart:visible').count(), pics0);
  await pane.locator('.sel-item input').first().fill('Logo công ty');
  expect.equal(await pane.locator('.sel-item input').first().inputValue(), 'Logo công ty');
  await page.locator('.grid:visible').first().focus();
  await page.keyboard.press('F5'); await page.locator('.dlg button:text-is("Đặc biệt…")').click();
  await page.locator('.dlg label:has-text("Đối tượng") input').check();
  await page.locator('.dlg button:text-is("OK")').click();
  expect.equal(await page.locator('.sh-pic.on:visible, .sh-chart.on:visible').count(), pics0, 'chọn mọi đối tượng');
  expect.equal(await pane.locator('.sel-item.on').count(), pics0, 'Ngăn Chọn đánh dấu theo');
  await page.keyboard.press('Escape');
  await findMenu('Chọn đối tượng');
  await page.waitForSelector('.obj-pick-layer');
  const ch = await page.locator('.sh-chart:visible').first().boundingBox();
  await page.mouse.move(ch.x - 8, ch.y - 8); await page.mouse.down(); await page.mouse.move(ch.x + 30, ch.y + 30, { steps: 4 }); await page.mouse.up();
  expect.equal(await page.locator('.sh-chart.on:visible').count(), 1, 'kéo khung chọn biểu đồ');
  await page.keyboard.press('Escape');
  expect.equal(await page.locator('.obj-pick-layer').count(), 0, 'Esc thoát chế độ chọn đối tượng');
};
