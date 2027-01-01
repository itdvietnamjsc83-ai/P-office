/* 31/12/2026 21:59 (S100): trong bảng lệnh Định dạng › Khi kéo, ba dấu tích là công tắc độc lập: bấm mục nào chỉ bật, tắt mục đó,
   bảng lệnh vẫn mở để tích tiếp nhiều mục; chỉ đóng khi bấm, chạm ra ngoài. Lệnh thường vẫn đóng menu như cũ. */
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1366, height: 768 });
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td');
  const H = '.doc-host:not([hidden]) ', M = '.pop-menu', item = (n) => page.locator(`${M} button`, { hasText: n }).first();
  const on = async (n) => (await item(n).getAttribute('aria-checked')) === 'true';
  const open = async () => { await page.locator('.ribbon button:has-text("Định dạng"):visible').last().click(); await page.waitForSelector(M); };
  const N = ['Hàng tự co theo cột', 'Cột tự co theo hàng', 'Luôn hiện đủ nội dung'];

  step('Ribbon › Định dạng: tích lần lượt cả ba mục, menu vẫn mở, dấu tích hiện ngay');
  await open(); for (const n of N) expect.equal(await on(n), false, n + ' mặc định tắt');
  for (const n of N) { await item(n).click(); await page.waitForTimeout(150); expect.equal(await page.locator(M).count() > 0, true, 'menu còn mở sau khi tích ' + n); expect.equal(await on(n), true, n + ' đã tích'); }
  step('Bấm lại một mục: chỉ mục đó tắt, hai mục kia giữ nguyên');
  await item(N[1]).click(); await page.waitForTimeout(150); expect.equal(await on(N[1]), false); expect.equal(await on(N[0]), true); expect.equal(await on(N[2]), true);
  step('Bấm ra nền bảng tính thì menu mới đóng; mở lại thấy đúng trạng thái đã chọn');
  await page.locator(`${H}td[data-a="E8"]`).click(); await page.waitForTimeout(150); expect.equal(await page.locator(M).count(), 0, 'menu đã đóng');
  await open(); expect.equal(await on(N[0]), true); expect.equal(await on(N[1]), false); expect.equal(await on(N[2]), true);
  step('Lệnh thường trong menu vẫn đóng menu sau khi bấm');
  await item('Độ rộng cột…').click(); await page.waitForTimeout(150); expect.equal(await page.locator(M).count(), 0); await page.keyboard.press('Escape'); await page.waitForTimeout(100);

  step('Chuột phải tên cột: cùng ba công tắc, tích nhiều mục liền');
  await page.locator(`${H}thead th`, { hasText: /^C$/ }).first().click({ button: 'right' }); await page.waitForSelector(M);
  await item(N[1]).click(); await page.waitForTimeout(150); expect.ok(await page.locator(M).count() > 0, 'menu chuột phải còn mở'); expect.equal(await on(N[1]), true);
  await item(N[0]).click(); await page.waitForTimeout(150); expect.equal(await on(N[0]), false); expect.equal(await on(N[1]), true);
  await page.keyboard.press('Escape'); await page.waitForTimeout(100); expect.equal(await page.locator(M).count(), 0);
  await open(); expect.equal(await on(N[0]), false); expect.equal(await on(N[1]), true); expect.equal(await on(N[2]), true); await page.keyboard.press('Escape');

  step('Màn hình chạm (điện thoại): chạm tích hai mục liền, chạm ra ngoài thì đóng');
  const ctx = await page.context().browser().newContext({ viewport: { width: 412, height: 915 }, hasTouch: true, isMobile: true, deviceScaleFactor: 1 });
  const m = await ctx.newPage(); await m.goto(baseURL + '#sheet'); await m.waitForSelector('.cells td');
  const mi = (n) => m.locator(`${M} button`, { hasText: n }).first();
  await m.locator('button:visible', { hasText: /^Trang đầu$/ }).last().tap(); await m.waitForTimeout(400);
  const fb = m.locator('button:visible', { hasText: /^Định dạng$/ }).last();
  expect.ok(await fb.count() > 0, 'có nút Định dạng trong bảng lệnh Trang đầu'); { await fb.tap(); await m.waitForSelector(M);
    await mi(N[0]).tap(); await m.waitForTimeout(300); await mi(N[2]).tap(); await m.waitForTimeout(200);
    expect.ok(await m.locator(M).count() > 0, 'menu còn mở trên màn hình chạm'); expect.ok(await m.locator('.m-sheet').count() > 0, 'bảng lệnh Trang đầu vẫn mở'); expect.equal(await mi(N[0]).getAttribute('aria-checked'), 'true'); expect.equal(await mi(N[2]).getAttribute('aria-checked'), 'true');
    await m.locator(`${H}td[data-a="C3"]`).tap(); await m.waitForTimeout(300); expect.equal(await m.locator(M).count(), 0, 'chạm ra ngoài thì đóng');
    await m.locator('button:visible', { hasText: /^Trang đầu$/ }).last().tap().catch(() => {}); await m.waitForTimeout(300); if (!(await fb.isVisible())) { await m.locator('button:visible', { hasText: /^Trang đầu$/ }).last().tap(); await m.waitForTimeout(300); }
    await fb.tap(); await m.waitForSelector(M); expect.equal(await mi(N[0]).getAttribute('aria-checked'), 'true', 'mở lại vẫn tích'); expect.equal(await mi(N[1]).getAttribute('aria-checked'), 'false');
    await mi('Độ rộng cột…').tap(); await m.waitForTimeout(300); expect.equal(await m.locator(M).count(), 0, 'lệnh thường vẫn đóng'); }
  await ctx.close();
};
