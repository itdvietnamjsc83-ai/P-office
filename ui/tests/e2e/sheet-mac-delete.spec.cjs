/* 31/12/2026 20:14 (S98): bàn phím Mac không có phím Delete riêng, phím "delete" gửi Backspace → phải xóa nội dung mọi ô đang bôi đen, định dạng giữ, không vào chế độ sửa.
   Máy Windows/Linux: Backspace vẫn xóa ô hiện hành rồi vào chế độ sửa (sheet-context canh). */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' }));
  await page.goto(baseURL); await page.locator('button.launch', { hasText: 'Sheet' }).first().click(); await page.waitForSelector('td[data-a="B2"]'); await page.waitForTimeout(300);
  const td = (a) => page.locator(`.doc-host:not([hidden]) td[data-a="${a}"]`), all = async () => Promise.all(['B2', 'C2', 'B3', 'C3', 'E5'].map(async (a) => (await td(a).textContent()).trim()));
  const drag = async (a, b) => { const p = await td(a).boundingBox(), q = await td(b).boundingBox(); await page.mouse.move(p.x + 9, p.y + 9); await page.mouse.down(); await page.mouse.move(q.x + 20, q.y + 9, { steps: 4 }); await page.mouse.up(); };
  for (const [a, v] of [['B2', '118'], ['C2', '-855'], ['B3', '7'], ['C3', '=B2+1'], ['E5', 'giữ']]) { await td(a).click(); await page.keyboard.type(v); await page.keyboard.press('Enter'); }
  await drag('B2', 'C3'); await page.keyboard.press('ControlOrMeta+b');
  step('Bôi đen bốn ô, nhấn phím delete của Mac: cả bốn ô trống, ô ngoài vùng còn nguyên');
  expect.deepEqual(await all(), ['118', '-855', '7', '119', 'giữ']);
  await page.keyboard.press('Backspace'); await page.waitForTimeout(200);
  expect.deepEqual(await all(), ['', '', '', '', 'giữ']); expect.equal(await page.locator('.cells textarea.cell-input').count(), 0, 'không vào chế độ sửa');
  step('Hoàn tác trả lại đủ; gõ lại thì chữ đậm còn');
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(200); expect.deepEqual(await all(), ['118', '-855', '7', '119', 'giữ']);
  await page.keyboard.press('Backspace'); await page.keyboard.type('9'); await page.keyboard.press('Enter'); await page.waitForTimeout(150);
  expect.equal(await td('B2').textContent(), '9'); expect.ok(await td('B2').evaluate((e) => [e, ...e.querySelectorAll('*')].some((x) => +getComputedStyle(x).fontWeight >= 600)), 'giữ định dạng');
  step('Vùng chọn rời bằng Ctrl/⌘ + bấm');
  await td('B2').click(); await page.keyboard.type('1'); await page.keyboard.press('Enter'); await td('B2').click(); await td('E5').click({ modifiers: [process.env.E2E_BROWSER === 'webkit' ? 'Meta' : 'Control'] }); await page.keyboard.press('Backspace'); await page.waitForTimeout(200);
  expect.deepEqual(await all(), ['', '', '', '', '']);
};
