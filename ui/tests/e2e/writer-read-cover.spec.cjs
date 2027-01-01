/* Chế độ đọc (lật màn, Esc), đổi chế độ xem giữ chỗ đang xem, trang bìa và tên/ẩn của hình giữ qua lưu – mở lại, Đếm từ của vùng chọn. */
const { join } = require('node:path');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])', ED = H + ' .body-ed';
  const tab = (n) => page.click(`${H} nav.tabs button.tab:text-is("${n}")`);
  const btn = (n) => page.locator(`${H} .ribbon button:has(.rb-label:text-is("${n}")), ${H} .ribbon button[aria-label="${n}"]`).first().click();
  const save = async (f) => { const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); await d.saveAs(f); };
  const open = async (f) => { await page.goto(baseURL); const [c] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await c.setFiles(f); await page.waitForFunction((E) => /Đoạn 90/.test(document.querySelector(E)?.textContent ?? ''), ED); await page.waitForTimeout(700); };
  const caret = (s, all) => page.evaluate(([E, s, all]) => { const p = [...document.querySelectorAll(E + ' p')].find((x) => x.textContent.startsWith(s)); p.scrollIntoView({ block: 'center' }); p.closest('[contenteditable]').focus({ preventScroll: true }); const r = document.createRange(); r.selectNodeContents(p); if (!all) r.collapse(false); const S = getSelection(); S.removeAllRanges(); S.addRange(r); }, [ED, s, !!all]);
  const topOf = (s) => page.evaluate(([E, s]) => [...document.querySelectorAll(E + ' p')].find((x) => x.textContent.startsWith(s)).getBoundingClientRect().top, [ED, s]);

  await page.goto(baseURL); await page.click('.launch-writer'); await page.waitForSelector(ED);
  await page.evaluate((E) => { const e = document.querySelector(E); e.innerHTML = Array.from({ length: 90 }, (_, i) => `<p>Đoạn ${i + 1}: nội dung soạn thảo dùng để kiểm tra việc lật màn hình khi đọc tài liệu dài nhiều trang trên máy tính.</p>`).join(''); e.dispatchEvent(new Event('input', { bubbles: true })); }, ED);
  await page.waitForTimeout(500);

  step('Đếm từ: có số dòng, có cột riêng cho vùng chọn');
  await caret('Đoạn 7:', true); await tab('Xem lại'); await btn('Đếm từ');
  const rows = await page.$$eval('.wc-tb tbody tr', (l) => l.map((r) => [...r.cells].map((c) => c.textContent)));
  expect.equal(rows[1][0], 'Từ'); expect.equal(rows[1][1], '24'); expect.ok(+rows[5][2].replace(/\D/g, '') >= 90 * +rows[5][1], 'số dòng ' + rows[5]);
  await page.keyboard.press('Escape');

  step('đổi chế độ xem rồi quay lại: vẫn ở đoạn đang xem');
  await caret('Đoạn 60:');
  for (const v of ['Chế độ đọc', 'Bố cục web', 'Dàn ý']) {
    await tab('Xem'); await btn(v); await page.waitForTimeout(400);
    if (v === 'Chế độ đọc') {
      const at = () => page.$eval('.read-at', (e) => e.textContent.match(/\d+/g).map(Number));
      const [, n] = await at(); expect.ok(n > 2, 'nhiều màn');
      await page.keyboard.press('Home'); await page.waitForTimeout(250); expect.equal((await at())[0], 1);
      await page.keyboard.press('PageDown'); await page.waitForTimeout(500); expect.equal((await at())[0], 2);
      const over = await page.evaluate((E) => { const vw = innerWidth; return [...document.querySelectorAll(E + ' > p')].flatMap((p) => [...p.getClientRects()]).filter((r) => (r.left < -1 && r.right > 1) || (r.left < vw - 1 && r.right > vw + 1)).length; }, ED);
      expect.equal(over, 0, 'không đoạn nào bị cắt ở mép màn');
      await page.keyboard.press('Escape'); await page.waitForTimeout(300); expect.equal(await page.locator(H + ' .view-read').count(), 0); await page.waitForTimeout(1300); await caret('Đoạn 60:'); continue;
    }
    await btn('Bố cục in'); await page.waitForTimeout(700); const y = await topOf('Đoạn 60:'); expect.ok(y > 100 && y < 860, `${v}: đoạn đang xem ở ${y}`);
  }

  step('trang bìa và hình: chữ bìa, tên hình, trạng thái ẩn giữ qua hai lần lưu');
  await caret('Đoạn 2:'); await tab('Chèn'); await btn('Trang bìa'); await page.locator('.pop-menu button').first().click(); await page.waitForTimeout(400);
  await page.evaluate((E) => { const p = [...document.querySelectorAll(E + ' p')].find((x) => x.textContent.startsWith('Đoạn 3:')); const i = document.createElement('img'); i.src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='; i.width = 40; i.height = 40; i.alt = 'Mô tả ảnh'; i.dataset.name = 'Logo đơn vị'; i.dataset.hidden = '1'; p.appendChild(i); p.closest('.body-ed').dispatchEvent(new Event('input', { bubbles: true })); }, ED);
  await page.waitForTimeout(300);
  const st = () => page.evaluate(([H, E]) => { const c = document.querySelector(H + ' .page.cover .ed'), i = document.querySelector(E + ' img'); return [c?.innerText.replace(/\s+/g, ' ').trim(), i?.alt, i?.dataset.name, i?.dataset.hidden, document.querySelectorAll(H + ' .body-sec .sheet').length]; }, [H, ED]);
  const a = await st(); expect.ok(a[0], 'có trang bìa');
  for (let k = 0; k < 2; k++) { const f = join(out, `bia-${k}.docx`); await save(f); await open(f); expect.deepEqual(await st(), a); await caret('Đoạn 5:'); await page.keyboard.type('x'); await page.keyboard.press('Backspace'); }
};
