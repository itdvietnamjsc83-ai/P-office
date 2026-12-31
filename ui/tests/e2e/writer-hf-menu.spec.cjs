/* W171: chuột phải vào đầu trang, chân trang mở luôn phần đó và hiện lệnh của nó: căn chữ, đầu dòng, số trang, chèn trường, đường kẻ, cách mép, trang đầu khác, xóa. */
const { join } = require('path');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(6000); const H = '.doc-host:not([hidden])', M = require('./lib/omenu.cjs')(page), errs = []; page.on('pageerror', (e) => errs.push(e.message));
  await page.goto(baseURL); await page.click('button.launch.launch-writer'); await page.waitForSelector('.body-ed'); await page.waitForTimeout(400); await M.set('<p>noi dung</p>');
  const slots = (p) => page.$$eval(`${H} .hf.${p}`, (x) => Array.from(x[0].querySelectorAll(':scope > .slot, .slot')).slice(0, 3).map((e) => e.innerText.replace(/\u200b/g, '').trim()).join('|'));
  const open = async (p) => { const l = page.locator(`${H} .hf.${p}`).first(); await l.scrollIntoViewIfNeeded(); await page.waitForTimeout(120); const b = await l.boundingBox(); await page.mouse.click(b.x + b.width / 2, b.y + b.height / 2, { button: 'right' }); await page.waitForSelector('.pop-menu'); await page.waitForTimeout(150); };
  step('Chuột phải vào chân trang trống: mở chân trang, hiện lệnh; chèn số trang giữa, kiểu i');
  await open('ftr'); expect.match(await M.head(), /^Chân trang · /); await page.screenshot({ path: join(out, 'hm-1.png') });
  await M.cmd('Số trang', 'Vị trí', 'Giữa'); expect.equal(await slots('ftr'), '|1|'); await open('ftr'); await page.locator('.pop-menu [role="menuitem"]:has-text("Số trang")').first().click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[role="menuitem"]:has-text("Kiểu số")').click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[role="menuitem"]').filter({ hasText: /^\s*i,/ }).click(); await W.settle(page); expect.equal(await slots('ftr'), '|i|');
  step('Gõ hai dòng ở đầu trang, thêm ký tự đầu dòng, xuống cấp, đánh số; căn phải');
  await open('hdr'); await M.close(); const s0 = page.locator(`${H} .hf.hdr.editing .slot`).first(); await s0.click(); await page.keyboard.type('Mot'); await page.keyboard.press('Enter'); await page.keyboard.type('Hai'); await W.settle(page);
  const r0 = async () => { const b = await s0.boundingBox(); await page.mouse.click(b.x + 12, b.y + b.height - 6, { button: 'right' }); await page.waitForSelector('.pop-menu'); await page.waitForTimeout(150); };
  const tx = () => page.$$eval(`${H} .hf.hdr .slot`, (x) => x.slice(0, 3).map((e) => e.innerText.replace(/\u200b/g, '').replace(/\u00a0/g, '_').trim().replace(/\n/g, '/')).join('|'));
  await s0.press('Control+a'); await r0(); await M.cmd('Đầu dòng và cấp', 'Thêm ký tự đầu dòng', '•'); expect.equal(await tx(), '• Mot/• Hai||'); await page.keyboard.press('End'); await r0(); await M.cmd('Đầu dòng và cấp', 'Xuống một cấp'); expect.match(await tx(), /• Mot\/ {4}• Hai/);
  await r0(); await M.cmd('Đầu dòng và cấp', 'Bỏ ký tự, số đầu dòng'); expect.match(await tx(), /Hai\|\|$/); await r0(); await M.cmd('Căn chữ', 'Phải'); expect.match(await tx(), /^\|\|.*Hai/);
  step('Đường kẻ dưới, cách mép, trang đầu khác; lưu mở lại; xóa');
  await open('hdr'); await M.cmd('Đường kẻ dưới', 'Độ dày', '2,25 pt').catch(async () => { await M.close(); await open('hdr'); await page.locator('.pop-menu [role="menuitem"]:has-text("Đường kẻ dưới")').click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[role="menuitem"]:has-text("Kiểu nét")').click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[role="menuitem"]').first().click(); await W.settle(page); }); expect.ok(await page.locator(`${H} .hf.hdr .hf-ln`).count(), 'có đường kẻ');
  await open('hdr'); await page.screenshot({ path: join(out, 'hm-2.png') }); const y0 = (await page.locator(`${H} .hf.hdr`).first().boundingBox()).y; await M.cmd('Cách mép giấy', 'Xa mép hơn 1 mm'); void y0;
  const f = join(out, 'hf-menu.docx'), a = await tx(); await open('hdr'); await M.cmd('Đóng đầu trang, chân trang'); expect.equal(await page.locator(`${H} .hf.editing`).count(), 0); await W.saveDocx(page, f); await W.openDocx(page, baseURL, f, /noi dung/); expect.equal(await tx(), a); expect.equal(await slots('ftr'), '|i|');
  await open('hdr'); await M.cmd('Trang đầu khác'); expect.match(await page.locator(`${H} .hf-tag:visible`).first().textContent(), /trang đầu/); await open('hdr'); await M.cmd('Trang đầu khác'); expect.equal(await tx(), a); await open('hdr'); await M.cmd('Xóa đầu trang'); expect.equal((await tx()).replace(/\|/g, ''), '');
  await open('ftr'); await M.cmd('Số trang', 'Xóa số trang'); expect.equal((await slots('ftr')).replace(/\|/g, ''), '');
  expect.equal(errs.join('; '), '');
};
