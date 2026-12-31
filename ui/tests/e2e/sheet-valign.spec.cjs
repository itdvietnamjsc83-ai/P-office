/* 31/12/2026 12:17, 12:25 (S87): Sheet thiếu nút căn chữ theo chiều cao hàng, hai nút cũ khó hiểu.
   Trang đầu › Căn chỉnh xếp như Excel: hàng trên Căn trên, Căn giữa dọc, Căn dưới, Hướng chữ; hàng dưới Căn trái, Căn giữa, Căn phải. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1366, height: 768 });
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td'); await page.keyboard.press('Shift+F11');
  const H = '.doc-host:not([hidden]) ', td = (a) => page.locator(`${H}td[data-a="${a}"]`).first();
  const go = async (a) => { await page.locator(`${H}.namebox`).first().fill(a); await page.keyboard.press('Enter'); await page.waitForTimeout(80); };
  const B = (n) => page.locator(`.ribbon button[aria-label="${n}"]:visible`).first(), on = async (n) => (await B(n).getAttribute('class')).includes('active');
  // chữ nằm ở đâu trong ô: khoảng hở trên và dưới
  const gap = (a) => td(a).evaluate((d) => { const w = document.createTreeWalker(d, NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode()) && !n.data.trim()); const g = document.createRange(); g.selectNodeContents(n); const x = g.getBoundingClientRect(), y = d.getBoundingClientRect(); return [x.top - y.top, y.bottom - x.bottom]; });
  const at = async (a) => { const [t, b] = await gap(a); return Math.abs(t - b) <= 4 ? 'giữa' : t < b ? 'trên' : 'dưới'; };

  step('Ba nút cạnh nhau, đúng thứ tự, mỗi nút một biểu tượng; ngay dưới là Căn trái, giữa, phải');
  await go('A1'); await page.keyboard.type('Thiết bị'); await page.keyboard.press('Tab'); await page.keyboard.type('1250'); await page.keyboard.press('Tab'); await page.keyboard.type('Ghi chú'); await page.keyboard.press('Enter');
  const x = []; for (const n of ['Căn trên', 'Căn giữa dọc', 'Căn dưới', 'Căn trái', 'Căn giữa', 'Căn phải']) x.push(await B(n).boundingBox());
  expect.ok(x[0].x < x[1].x && x[1].x < x[2].x && Math.abs(x[0].y - x[2].y) < 2, 'Căn trên, giữa, dưới liền một hàng');
  for (const i of [0, 1, 2]) expect.ok(Math.abs(x[i].x - x[i + 3].x) < 3 && x[i + 3].y > x[i].y, 'nút ngang nằm thẳng dưới nút dọc');
  expect.equal(new Set(await Promise.all(['Căn trên', 'Căn giữa dọc', 'Căn dưới'].map((n) => B(n).innerHTML()))).size, 3, 'ba biểu tượng khác nhau');

  step('Kéo hàng 1 cao 80 điểm ảnh; bấm từng nút: chữ và số lên mép trên, vào giữa, xuống mép dưới');
  const bar = await page.locator(`${H}tbody tr:has(td[data-a="A1"]) .row-rsz`).first().boundingBox();
  await page.mouse.move(bar.x + 10, bar.y + bar.height / 2); await page.mouse.down(); await page.mouse.move(bar.x + 10, bar.y + 60, { steps: 5 }); await page.mouse.up(); await page.waitForTimeout(150);
  await go('A1:C1'); expect.equal(await at('A1'), 'dưới', 'mặc định sát mép dưới như Excel'); expect.equal(await on('Căn dưới'), true, 'nút Căn dưới đang sáng');
  for (const [n, w] of [['Căn trên', 'trên'], ['Căn giữa dọc', 'giữa'], ['Căn dưới', 'dưới'], ['Căn giữa dọc', 'giữa']]) {
    await B(n).click(); await page.waitForTimeout(120); for (const a of ['A1', 'B1', 'C1']) expect.equal(await at(a), w, `${n}: ô ${a}`);
    for (const k of ['Căn trên', 'Căn giữa dọc', 'Căn dưới']) expect.equal(await on(k), k === n, `${n}: nút ${k}`);
  }
  await page.screenshot({ path: join(out, 'sheet-valign.png') });
  await page.keyboard.press('Control+z'); await page.waitForTimeout(120); expect.equal(await at('A1'), 'dưới', 'Hoàn tác'); await page.keyboard.press('Control+y'); await page.waitForTimeout(120); expect.equal(await at('A1'), 'giữa', 'Làm lại');

  step('Hướng chữ: xoay lên, chọn lại lần nữa thì về chữ ngang');
  await go('C1'); const rot = async (n) => { await B('Hướng chữ').click(); await page.locator('.pop-menu button', { hasText: n }).first().click(); await page.waitForTimeout(200); };
  await rot('Xoay chữ lên'); expect.equal(await on('Hướng chữ'), true); const q = await gap('C1'); expect.ok(q[0] > -2 && q[1] > -2, 'chữ xoay nằm gọn trong ô');
  await rot('Xoay chữ lên'); expect.equal(await on('Hướng chữ'), false, 'về chữ ngang');

  step('Lưu XLSX rồi mở lại: vẫn căn giữa hàng');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); const f = join(out, 'valign.xlsx'); await dl.saveAs(f);
  await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open');
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(f);
  await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(300);
  expect.equal(await at('A1'), 'giữa'); expect.equal(await at('B1'), 'giữa');
};
