/* Góp ý 20/12/2026 (APK 1.0.11, màn trong Z Fold):
   - Chế độ đọc chỉ hiện một góc trang (trang cao bằng chữ, thanh Chế độ đọc che đầu trang) → trang cao ít nhất bằng khung nhìn, chữ không bị che;
   - Bố cục web không hiện trang (bề rộng 0 khi thu phóng ≠ 100%) → trang rộng theo khung nhìn ở mọi mức thu phóng;
   - Cỡ giao diện A+ đẩy chữ ra ngoài màn hình → tự lùi về cỡ lớn nhất vừa màn hình, khóa nút A+.
   Kiểm cả bản máy tính (Chế độ đọc, Bố cục web dùng chung). */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const open = async (vp, ff) => {
    const ctx = await browser.newContext({ viewport: vp, hasTouch: !!ff });
    const page = await ctx.newPage();
    await page.goto(baseURL + (ff ? '?ff=' + ff : ''));
    await page.waitForSelector('.launch-writer');
    await page.locator('.launch-writer').first().click();
    await page.waitForSelector('.body-ed');
    await page.waitForTimeout(500);
    return { ctx, page };
  };
  const box = (page, sel) => page.evaluate((s) => { const pg = document.querySelector('.doc-host:not([hidden]) .body-sec .page, .doc-host:not([hidden]) .page'); const e = s === '.writer-scroll' ? pg.closest('.writer-scroll') : document.querySelector('.doc-host:not([hidden]) ' + s); const r = e.getBoundingClientRect(); return { x: r.x, y: r.y, w: r.width, h: r.height, b: r.bottom }; }, sel);

  for (const [vp, ff] of [[{ width: 884, height: 1030 }, 'tablet'], [{ width: 1366, height: 900 }, null]]) {
    const { ctx, page } = await open(vp, ff);
    const who = ff ? 'Màn trong' : 'Máy tính';
    step(who + ': Chế độ đọc – trang đầy khung nhìn, thanh đọc không che trang');
    await page.locator('.st-view[title="Chế độ đọc"]').click();
    await page.waitForTimeout(400);
    const sc = await box(page, '.writer-scroll');
    const pg = await box(page, '.page');
    expect.ok(pg.h >= sc.h * 0.8, 'trang cao gần bằng khung nhìn: ' + pg.h + ' / ' + sc.h);
    const bar = await page.locator('.read-bar').boundingBox();
    expect.ok(bar.y + bar.height <= pg.y + 2, 'thanh Chế độ đọc nằm trên trang, không che');
    await page.keyboard.press('Escape');
    step(who + ': Bố cục web – trang rộng theo khung nhìn, cả khi thu phóng 55%');
    await page.locator('.st-view[title="Bố cục web"]').click();
    await page.waitForTimeout(300);
    let w = await box(page, '.page');
    const scw = await box(page, '.writer-scroll');
    expect.ok(w.w > scw.w * 0.8, 'trang web rộng: ' + w.w);
    await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: -45 })));
    await page.waitForTimeout(400);
    w = await box(page, '.page');
    const sc2 = await box(page, '.writer-scroll');
    expect.ok(w.w > sc2.w * 0.8 && w.w <= sc2.w, 'thu phóng 55%: trang vẫn rộng theo khung nhìn: ' + w.w + ' / ' + sc2.w);
    await ctx.close();
  }

  step('Màn trong 884 px: A+ dừng ở cỡ lớn nhất vừa màn hình, không có chữ nào tràn ra ngoài');
  const { ctx, page } = await open({ width: 884, height: 1030 }, 'tablet');
  const aplus = page.locator('button[aria-label="Phóng to giao diện"]');
  for (let i = 0; i < 6 && !(await aplus.isDisabled()); i++) { await aplus.click(); await page.waitForTimeout(250); }
  const ui = +(await page.evaluate(() => localStorage.getItem('poffice.uiScale')));
  expect.ok(ui >= 110 && ui < 150, 'cỡ giao diện dừng ở mức vừa màn hình: ' + ui);
  expect.ok(await aplus.isDisabled(), 'nút A+ bị khóa');
  const fit = await page.evaluate(() => { const sb = document.querySelector('.statusbar'), sl = sb.querySelector('.st-left'), sr = sb.querySelector('.st-right'); return sr.getBoundingClientRect().right <= sb.getBoundingClientRect().right + 1 && sl.scrollWidth <= sl.clientWidth + 1; });
  expect.ok(fit, 'thanh trạng thái hiện đủ');
  step('Mở rộng màn hình (1280 px) → A+ mở lại; thu về 884 px → tự lùi cỡ vừa màn hình');
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.waitForTimeout(400);
  expect.ok(!(await aplus.isDisabled()), 'màn rộng: A+ dùng được');
  await aplus.click(); await page.waitForTimeout(250);
  await page.setViewportSize({ width: 884, height: 1030 });
  await page.waitForTimeout(600);
  const ui2 = +(await page.evaluate(() => localStorage.getItem('poffice.uiScale')));
  expect.ok(ui2 <= ui, 'thu màn hình: cỡ giao diện tự lùi về ' + ui2);
  step('Không bao giờ tự thu nhỏ dưới 100%');
  await page.evaluate(() => localStorage.setItem('poffice.uiScale', '100'));
  await page.setViewportSize({ width: 600, height: 960 });
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-ui-scale', { detail: 100 })));
  await page.waitForTimeout(500);
  expect.equal(await page.evaluate(() => localStorage.getItem('poffice.uiScale')), '100');
  await ctx.close();

  for (const [W, u] of [[884, 90], [680, 90], [680, 100]]) {
    step('Màn trong ' + W + ' px, cỡ ' + u + '%: vào Xem trước khi in – thanh trạng thái và cỡ giao diện không đổi');
    const { ctx: c2, page: p2 } = await open({ width: W, height: 1030 }, 'tablet');
    await p2.evaluate((x) => window.dispatchEvent(new CustomEvent('po-ui-scale', { detail: x })), u);
    await p2.evaluate((x) => localStorage.setItem('poffice.uiScale', String(x)), u);
    await p2.waitForTimeout(300);
    const st = () => p2.evaluate(() => { const sb = document.querySelector('.doc-host:not([hidden]) .statusbar') || document.querySelector('.statusbar'); return { h: Math.round(sb.getBoundingClientRect().height), fs: getComputedStyle(sb).fontSize, ui: localStorage.getItem('poffice.uiScale') }; });
    const before = await st();
    await p2.locator('.st-view[title^="Xem trước khi in"]').click();
    await p2.waitForTimeout(500);
    const after = await st();
    expect.equal(JSON.stringify(after), JSON.stringify(before), 'thanh trạng thái giữ nguyên khi Xem trước khi in');
    expect.ok(!(await p2.locator('.st-esc').isVisible()), 'máy cảm ứng không ghi "Esc để đóng"');
    await c2.close();
  }
};
