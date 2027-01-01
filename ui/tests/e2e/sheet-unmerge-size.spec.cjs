/* 29/12/2026 16:47 (S68): bỏ gộp ô làm kích thước các ô nhảy lung tung – chữ Xuống dòng vừa tách ra nằm trong một cột hẹp nên hàng tự cao vọt,
   đẩy cả bảng. Gộp, bỏ gộp, Hoàn tác, Làm lại không được đổi độ rộng cột, chiều cao hàng nào. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1500, height: 1000 });
  const H = '.doc-host:not([hidden]) ', MG = '.ribbon button:has(.rb-label:text-is("Gộp & căn giữa")):visible';
  const size = () => page.evaluate((H) => { const t = document.querySelector(H + '.sheet-scroll:not(.pane) table.cells'), o = []; t.querySelectorAll('thead th').forEach((d) => o.push('cột ' + d.textContent + '=' + Math.round(d.getBoundingClientRect().width))); t.querySelectorAll('tbody tr[data-r]').forEach((d) => o.push('hàng ' + (+d.dataset.r + 1) + '=' + Math.round(d.getBoundingClientRect().height))); return o; }, H);
  const same = async (a, what) => { await page.waitForTimeout(250); const b = await size(); expect.equal(b.filter((x) => !a.includes(x)).join(', '), '', what + ': không cột, hàng nào đổi kích thước'); };
  const go = async (a) => { await page.locator(`${H}.namebox`).first().fill(a); await page.keyboard.press('Enter'); await page.waitForTimeout(150); };
  step('Trang tính mới: ô Xuống dòng, gộp A2:F2 rồi bỏ gộp');
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td');
  await go('A2'); await page.keyboard.type('Kính gửi Quý khách hàng, công ty chúng tôi xin gửi bảng chào giá thiết bị kèm theo'); await page.keyboard.press('Enter');
  await go('A2:F2'); await page.locator(MG).first().click(); await page.waitForTimeout(200);
  await page.locator('.ribbon button:has(.rb-label:text-is("Xuống dòng")):visible').first().click(); await page.waitForTimeout(300);
  const s0 = await size();
  await page.locator(MG).first().click(); await same(s0, 'bỏ gộp');
  expect.equal(await page.locator(`${H}.sheet-scroll:not(.pane) td[data-a="B2"]`).count(), 1, 'đã bỏ gộp');
  await page.keyboard.press('Control+z'); await same(s0, 'Hoàn tác');
  await page.keyboard.press('Control+y'); await same(s0, 'Làm lại');
  step('Tệp có sẵn: bỏ gộp từng ô tiêu đề, tên công ty; hàng có và không có chiều cao đặt sẵn');
  const f = join(out, 'unmerge.xlsx'); execFileSync('python3', ['-I', join(fixtures, 'make_print_same.py'), f, 'auto']);
  await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open');
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(f);
  await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(400);
  const s1 = await size();
  for (const a of ['A1', 'A2', 'A8', 'C14', 'C15']) { await go(a); await page.locator(MG).first().click(); await same(s1, 'bỏ gộp ' + a); }
  step('Gộp lại vùng đang có chữ Xuống dòng: hàng giữ nguyên');
  await go('A2:F2'); await page.locator(MG).first().click(); await same(s1, 'gộp lại A2:F2');
};
