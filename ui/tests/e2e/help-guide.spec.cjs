/* 27/12/2026 – C8: hướng dẫn và bảng phím tắt nằm trong phần mềm, không mở trang GitHub (kho riêng tư thì nhân viên không vào được) */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.addInitScript(() => { window.__urls = []; window.open = (u) => { window.__urls.push(u); return null; }; });
  await page.goto(baseURL);
  const dlg = page.locator('.dlg[aria-label="Hướng dẫn sử dụng"]'), head = dlg.locator('.guide-body h2');
  const gone = () => dlg.waitFor({ state: 'detached' });
  const menu = async (name) => { await page.locator('.doc-tabs [aria-label="Trợ giúp"], .doc-tabs [title^="Trợ giúp"]').first().click(); await page.getByText(name, { exact: true }).last().click(); await dlg.waitFor(); };
  step('Nút Trợ giúp › Hướng dẫn sử dụng: mở trong phần mềm, bấm từng mục đều có nội dung, không tràn ngang');
  await menu('Hướng dẫn sử dụng'); expect.equal(await head.innerText(), 'Giới thiệu');
  const tabs = dlg.locator('.guide nav button'); expect.equal(await tabs.count(), 10);
  for (const b of await tabs.all()) {
    await b.click(); expect.equal(await head.innerText(), (await b.innerText()).trim());
    const r = await dlg.locator('.guide-body').evaluate((e) => ({ over: e.scrollWidth - e.clientWidth, text: e.innerText, top: e.scrollTop }));
    expect.ok(r.over <= 0 && r.top === 0 && r.text.length > 150, JSON.stringify([r.over, r.top, r.text.length])); expect.ok(!/\*\*|github/i.test(r.text), 'không sót ký hiệu, không dẫn tới GitHub');
  }
  await page.keyboard.press('Escape'); await gone();
  step('Bảng phím tắt: mở thẳng mục phím tắt, đủ năm bảng');
  await menu('Bảng phím tắt'); expect.equal(await head.innerText(), 'Bảng phím tắt'); expect.equal(await dlg.locator('table.keys').count(), 5); expect.ok((await dlg.innerText()).includes('Ctrl+Shift+S hoặc F12'));
  step('Menu hệ điều hành: đang mở vẫn chuyển đúng mục; nút Đóng đóng được');
  await page.evaluate(() => window.__poMenu('help')); await page.waitForFunction(() => document.querySelector('.guide-body h2')?.textContent === 'Giới thiệu'); expect.equal(await dlg.count(), 1);
  await page.evaluate(() => window.__poMenu('keys')); await page.waitForFunction(() => document.querySelector('.guide-body h2')?.textContent === 'Bảng phím tắt');
  await dlg.locator('.dlg-foot .btn').click(); await gone();
  step('Trong Writer: vừa mở hướng dẫn vừa gõ được, chữ gõ không rơi vào hộp');
  await page.locator('.launch-writer').click(); const doc = page.locator('.doc-host:not([hidden]) .body-ed').first(); await doc.waitFor();
  await page.evaluate(() => window.__poMenu('keys')); await dlg.waitFor();
  const b = await dlg.boundingBox(); await page.mouse.click(b.x + b.width / 2, b.y + b.height + 25); // phần trang giấy còn lộ dưới hộp
  await page.keyboard.type('vua doc vua go'); expect.ok((await doc.innerText()).includes('vua doc vua go')); expect.equal(await dlg.count(), 1);
  step('Cửa sổ hẹp: hộp nằm trong màn hình, nội dung còn chỗ đọc');
  await page.setViewportSize({ width: 360, height: 740 });
  const s = await dlg.evaluate((e) => { const r = e.getBoundingClientRect(), b = e.querySelector('.guide-body'); return { in: r.left >= 0 && r.right <= innerWidth && r.bottom <= innerHeight, h: b.clientHeight > 250, over: b.scrollWidth > b.clientWidth }; });
  expect.equal(JSON.stringify(s), '{"in":true,"h":true,"over":false}');
  await page.setViewportSize({ width: 1366, height: 800 }); await dlg.locator('.dlg-foot .btn').click(); await gone();
  expect.equal((await page.evaluate(() => window.__urls)).length, 0);
};
