/* Đợt 4d: tự lưu phục hồi – gõ vào Writer, đóng cửa sổ đột ngột (không lưu) → mở lại: Center liệt kê tài liệu, Mở → nội dung còn nguyên */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  // rút ngắn chu kỳ chụp và ngưỡng “phiên đã chết” cho kiểm thử
  await page.goto(baseURL); await page.waitForTimeout(400); // chờ trang chủ ghi xong địa chỉ
  await page.evaluate(() => { localStorage.setItem('poffice.rec.every', '600'); localStorage.setItem('poffice.rec.stale', '1500'); });
  await page.goto('about:blank'); await page.goto(baseURL + '#writer'); // không dùng reload: Center vừa mở đang ghi lại #center, tải lại đúng lúc đó thì mất #writer
  await page.waitForSelector('.writer-scroll .body-ed');
  step('gõ chữ chưa lưu → sau ~1 giây có bản chụp trong IndexedDB');
  await page.click('.body-ed p');
  await page.keyboard.press('ControlOrMeta+Home');
  await page.keyboard.type('PHUC_HOI_OK ');
  const count = () => page.evaluate(() => new Promise((res) => { const rq = indexedDB.open('poffice', 1); rq.onsuccess = () => { const db = rq.result; try { const t = db.transaction('recovery', 'readonly').objectStore('recovery').getAll(); t.onsuccess = () => { res(t.result.length); db.close(); }; t.onerror = () => res(-1); } catch { res(-1); } }; rq.onerror = () => res(-1); }));
  let n = 0; for (let i = 0; i < 30 && n <= 0; i++) { await page.waitForTimeout(500); n = await count(); }
  expect.ok(n > 0, 'chưa có bản chụp tự lưu sau 15 giây');
  step('đóng trang đột ngột (không lưu), chờ quá ngưỡng nhịp tim → mở lại Center: có khung Phục hồi tài liệu');
  // cùng origin, cần cùng localStorage/IndexedDB → dùng chính context cũ: mở trang mới rồi đóng trang cũ
  const ctx = page.context();
  const p2 = await ctx.newPage();
  await page.close();
  await p2.waitForTimeout(1800);
  await p2.goto(baseURL);
  await p2.waitForSelector('.recover-box', { timeout: 15000 });
  await p2.screenshot({ path: join(out, 'recovery-center.png') });
  expect.match(await p2.$eval('.recover-box', (e) => e.textContent), /Ke_hoach_2026\.docx/);
  step('Mở → Writer hiện nội dung đã gõ; khung phục hồi biến mất');
  await p2.click('.recover-box button:has-text("Mở")');
  await p2.waitForFunction(() => Array.from(document.querySelectorAll('.body-ed')).some((e) => e.textContent?.includes('PHUC_HOI_OK')), null, { timeout: 15000 });
  await p2.click('.doc-tab.home');
  await p2.waitForFunction(() => !document.querySelector('.recover-box'), null, { timeout: 10000 });
};
