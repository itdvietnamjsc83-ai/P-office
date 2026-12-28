/* 28/12/2026 – Nút Lọc ở ô tiêu đề đang được chọn phải bấm được: ô vuông điền ở góc ô từng che nút, bấm mũi tên thành kéo điền. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ';
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td'); await page.keyboard.press('Shift+F11').catch(() => {}); await page.waitForTimeout(300);
  const go = async (a) => { const nb = page.locator('.namebox:visible').first(); await nb.fill(a); await nb.press('Enter'); };
  await go('A1'); for (const [i, r] of [['Tên', 'Số'], ['An', '1'], ['Bình', '2'], ['Chi', '3']].entries()) { await go('A' + (i + 1)); await page.keyboard.type(r[0]); await page.keyboard.press('Tab'); await page.keyboard.type(r[1]); await page.keyboard.press('Enter'); }
  step('Bật Lọc, chọn ô tiêu đề rồi bấm mũi tên: bảng lọc mở ra');
  await go('A2'); await page.click('nav.tabs button.tab:text-is("Dữ liệu")'); await page.locator('.ribbon:visible .rb-btn:has(.rb-label:text-is("Lọc"))').first().click(); await page.waitForTimeout(300);
  for (const a of ['A1', 'B1']) {
    await go(a); await page.waitForTimeout(150); const b = await page.locator(`${H}td[data-a="${a}"]`).first().boundingBox();
    await page.mouse.click(b.x + b.width - 9, b.y + b.height - 9); /* giữa nút khi hàng cao 20 px */ await page.waitForSelector('.flt-pop', { timeout: 3000 }); await page.keyboard.press('Escape'); await page.waitForSelector('.flt-pop', { state: 'detached' });
  }
  expect.ok(true);
};
