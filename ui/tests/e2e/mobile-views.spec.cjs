/* Góp ý 20/12/2026 (APK 1.0.11, màn trong Z Fold):
   - Chế độ đọc chỉ hiện một góc trang (trang cao bằng chữ, thanh Chế độ đọc che đầu trang) → trang cao ít nhất bằng khung nhìn, chữ không bị che;
   - Bố cục web không hiện trang (bề rộng 0 khi thu phóng ≠ 100%) → trang rộng theo khung nhìn ở mọi mức thu phóng;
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

  // (bản di động còn kiểm cỡ giao diện A+ trên màn cảm ứng – phần Shell riêng của nhánh di động)
};
