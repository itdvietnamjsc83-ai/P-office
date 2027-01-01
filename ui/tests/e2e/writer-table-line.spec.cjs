/* W171: bấm vào đường kẻ bảng thì tô đậm đường đó; chuột phải đổi nét, độ dày, màu, áp dụng cho cạnh, đường, mọi đường; bỏ đường. Kéo đường vẫn đổi cỡ như trước. */
const { join } = require('path');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(6000); const H = '.doc-host:not([hidden])', M = require('./lib/omenu.cjs')(page), errs = []; page.on('pageerror', (e) => errs.push(e.message));
  await page.goto(baseURL); await page.click('button.launch.launch-writer'); await page.waitForSelector('.body-ed'); await page.waitForTimeout(400);
  const row = (a) => `<tr>${a.split('').map((x) => `<td style="width:180px;border:1px solid #000"><p>${x}</p></td>`).join('')}</tr>`;
  await M.set(`<p>dau</p><table style="border-collapse:collapse;width:540px"><tbody>${row('ABC')}${row('DEF')}${row('GHI')}</tbody></table><p>cuoi</p>`);
  const box = (i) => page.locator(`${H} .body-ed td`).nth(i).boundingBox();
  /** đường dưới (h) hoặc phải (v) của ô i */
  const at = async (i, ax, button) => { const b = await box(i); const x = ax === 'h' ? b.x + b.width / 2 : b.x + b.width, y = ax === 'h' ? b.y + b.height : b.y + b.height / 2; await page.mouse.move(x, y); await page.waitForTimeout(60); await page.mouse.click(x, y, { button }); await page.waitForTimeout(150); };
  const hl = () => page.$$eval(`${H} .tl-hl i`, (x) => x.length);
  const side = (i, s) => page.locator(`${H} .body-ed td`).nth(i).evaluate((e, s) => { const c = getComputedStyle(e); return c['border' + s + 'Style'] + ' ' + c['border' + s + 'Color'] + ' ' + (Math.round(parseFloat(c['border' + s + 'Width']) * 10) / 10); }, s);

  step('Bấm trái vào đường ngang giữa: tô đậm; bấm chỗ khác: hết tô');
  const w0 = (await box(0)).width; await at(1, 'h', 'left'); expect.ok((await hl()) > 0, 'đường được tô'); await page.screenshot({ path: join(out, 'tl-1.png') });
  await page.locator(`${H} .body-ed td`).nth(4).click(); expect.equal(await hl(), 0);
  step('Chuột phải: màu đỏ, nét đứt cho cả đường; đường khác giữ nguyên; Hoàn tác');
  const keep = await side(3, 'Bottom');
  await at(1, 'h', 'right'); expect.equal(await M.head(), 'Đường kẻ ngang của bảng'); await page.screenshot({ path: join(out, 'tl-2.png') }); await M.cmd('Kiểu nét', 'Nét đứt');
  for (const i of [0, 1, 2]) expect.match(await side(i, 'Bottom'), /^dashed/); expect.equal(await side(3, 'Bottom'), keep);
  await M.undo(); expect.doesNotMatch(await side(1, 'Bottom'), /dashed/); await M.redo(); expect.match(await side(1, 'Bottom'), /^dashed/);
  await at(1, 'h', 'right'); await page.locator('.pop-menu').first().locator('[role="menuitem"]:has-text("Màu")').click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[title*="#FF0000"]').first().click(); await W.settle(page); expect.match(await side(0, 'Bottom'), /dashed rgb\(255, 0, 0\)/);
  step('Áp dụng cho chỉ cạnh ô này rồi bỏ; mọi đường dọc dày 3 pt');
  await at(4, 'v', 'right'); expect.equal(await M.head(), 'Đường kẻ dọc của bảng'); await page.locator('.pop-menu [role="menuitem"]:has-text("Áp dụng cho")').click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[role="menuitem"]:has-text("Chỉ cạnh")').click(); await page.waitForTimeout(200); expect.equal(await hl(), 1);
  if (!(await page.locator('.pop-menu').count())) throw new Error('chọn phạm vi xong menu phải còn mở'); await M.cmd('Bỏ đường này'); expect.match(await side(4, 'Right'), /^(none|hidden)/); expect.doesNotMatch(await side(1, 'Right'), /^(none|hidden)/);
  await at(1, 'v', 'right'); await page.locator('.pop-menu [role="menuitem"]:has-text("Áp dụng cho")').click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[role="menuitem"]:has-text("Mọi đường dọc")').click(); await page.waitForTimeout(200); await M.cmd('Độ dày', '3 pt'); for (const i of [0, 1, 2, 6, 7]) expect.match(await side(i, 'Right'), / (4|3)(\.\d)?$/);
  step('Lưu, mở lại giữ nguyên từng đường');
  const all = async () => { const r = []; for (let i = 0; i < 9; i++) for (const s of ['Right', 'Bottom']) r.push((await side(i, s)).replace(/^(none|hidden).*/, '-')); return r.join('/'); };
  const b = await all(), f = join(out, 'table-line.docx'); await W.saveDocx(page, f); await W.openDocx(page, baseURL, f, /cuoi/); expect.equal(await all(), b); await page.screenshot({ path: join(out, 'tl-3.png') });
  step('Ảnh nằm đè lên đường kẻ: bấm là chọn ảnh, không chọn đường');
  await page.evaluate(() => { const c = document.querySelectorAll('.doc-host:not([hidden]) .body-ed td')[4]; c.querySelector('p').innerHTML = '<img src="data:image/svg+xml,%3Csvg xmlns=%22http://www.w3.org/2000/svg%22 width=%2280%22 height=%2260%22/%3E" style="width:80px;height:60px;position:relative;top:30px">'; });
  { const b = await page.locator(`${H} .body-ed td img`).boundingBox(), c = await box(4); await page.mouse.click(b.x + 40, c.y + c.height); await page.waitForTimeout(150); expect.equal(await hl(), 0); await page.mouse.click(b.x + 40, c.y + c.height, { button: 'right' }); await page.waitForSelector('.pop-menu'); expect.equal(await M.head(), 'Ảnh'); await M.close(); await page.evaluate(() => document.querySelector('.doc-host:not([hidden]) .body-ed td img').remove()); await page.locator(`${H} .body-ed td`).nth(8).click(); }
  step('Đang bôi đen cả bảng: chuột phải đúng đường kẻ, sát đường kẻ đều ra menu của bảng, vẫn chọn cả bảng (L40-03)');
  { const c = await box(4), sel = () => page.locator(`${H} .body-ed td.tsel`).count(), b0 = await all(); await page.mouse.move(c.x + 30, c.y + 10); await page.locator(`${H} .tt-handle`).click(); await page.waitForTimeout(150); expect.equal(await sel(), 9);
    for (const [x, y] of [[c.x + c.width, c.y + c.height / 2], [c.x + c.width - 2, c.y + c.height / 2], [c.x + c.width / 2, c.y + c.height], [c.x + c.width / 2, c.y + c.height - 2], [c.x + c.width / 2, c.y + c.height / 2]]) {
      await page.mouse.move(x, y); await page.waitForTimeout(60); await page.mouse.click(x, y, { button: 'right' }); await page.waitForSelector('.pop-menu'); await page.waitForTimeout(100);
      expect.ok(!/Đường kẻ/.test((await page.locator('.pop-menu').first().textContent()).slice(0, 30)), 'không ra menu đường kẻ'); expect.ok(await page.locator('.pop-menu [role="menuitem"]:has-text("Thuộc tính bảng")').count(), 'có lệnh của bảng'); expect.equal(await hl(), 0); expect.equal(await sel(), 9); await M.close(); expect.equal(await sel(), 9);
    }
    await page.locator(`${H} .body-ed td`).nth(0).click(); expect.equal(await sel(), 0); await at(1, 'h', 'right'); expect.equal(await M.head(), 'Đường kẻ ngang của bảng'); await M.close(); expect.equal(await all(), b0); await page.locator(`${H} .body-ed td`).nth(0).click(); }
  step('Kéo đường dọc vẫn đổi độ rộng cột');
  const q = await box(0), w1 = q.width; await page.mouse.move(q.x + q.width, q.y + q.height / 2); await page.waitForTimeout(80); await page.mouse.down(); await page.mouse.move(q.x + q.width + 40, q.y + q.height / 2, { steps: 5 }); await page.mouse.up(); await W.settle(page); expect.ok((await box(0)).width > w1 + 20, 'cột rộng ra'); void w0;
  expect.equal(errs.join('; '), '');
};
