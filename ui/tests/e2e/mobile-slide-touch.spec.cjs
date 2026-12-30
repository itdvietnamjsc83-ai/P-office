/* 26/12/2026 – Slide trên màn cảm ứng: mã Slide chỉ nghe sự kiện chuột (mousedown/mousemove/mouseup) nên ngón tay KÉO hình, tay nắm,
   đường nối không có tác dụng (Chrome chỉ tự sinh click cho chạm). formfactor installTouchDrag phát chuỗi chuột tương đương khi ngón tay
   kéo trên .sl-shape/.handle/.rot-h/.ln-h/.ln-draw…; chạm không kéo vẫn do Chrome xử lý. Kiểm: chạm chọn hình (8 tay nắm), kéo hình đi
   đúng khoảng, kéo tay nắm góc đổi cỡ, kéo hai ngón không di chuyển hình (chụm phóng), điện thoại cũng kéo được. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const swipe = async (ctx, page, x0, y0, x1, y1, steps = 10) => {
    const cdp = await ctx.newCDPSession(page);
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: x0, y: y0 }] });
    for (let i = 1; i <= steps; i++) { await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: x0 + (x1 - x0) * i / steps, y: y0 + (y1 - y0) * i / steps }] }); await page.waitForTimeout(25); }
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
    await cdp.detach();
    await page.waitForTimeout(350);
  };
  const info = (page) => page.evaluate(() => {
    const s = [...document.querySelectorAll('.doc-host:not([hidden]) .sl-shape')].filter((e) => !e.closest('.thumb')).sort((a, b) => b.getBoundingClientRect().width - a.getBoundingClientRect().width)[0];
    const r = s.getBoundingClientRect();
    return { x: Math.round(r.x), y: Math.round(r.y), w: Math.round(r.width), h: Math.round(r.height), sel: s.classList.contains('sel'), handles: s.querySelectorAll('.handle').length, pos: s.style.left + ' ' + s.style.top };
  });
  for (const [vp, ff] of [[{ width: 884, height: 1030 }, 'tablet'], [{ width: 412, height: 892 }, 'phone']]) {
    const who = ff === 'tablet' ? 'Màn trong' : 'Điện thoại';
    const ctx = await browser.newContext({ viewport: vp, hasTouch: true });
    const page = await ctx.newPage();
    await page.goto(baseURL + '?ff=' + ff + '#slide');
    await page.waitForSelector('.doc-host:not([hidden]) .sl-shape');
    // bộ mẫu: trang chiếu 2 có một hình (trang 1 chỉ có chỗ giữ chỗ) → chạm dải thu nhỏ sang trang 2
    await page.locator('.doc-host:not([hidden]) .thumbs .thumb').nth(1).tap();
    // sân khấu dựng xong (hình trên trang chiếu chính rộng hơn hình trong dải thu nhỏ)
    await page.waitForFunction(() => [...document.querySelectorAll('.doc-host:not([hidden]) .sl-shape')].some((s) => !s.closest('.thumb') && s.getBoundingClientRect().width > 60));
    await page.waitForTimeout(500);
    step(who + ': chạm vào hình → chọn, hiện 8 tay nắm; ngón tay kéo hình → hình đi theo');
    const a = await info(page);
    await page.touchscreen.tap(a.x + a.w / 2, a.y + a.h / 2);
    await page.waitForTimeout(300);
    const b = await info(page);
    expect.ok(b.sel && b.handles === 8, who + ': chạm chọn hình: ' + JSON.stringify(b));
    // kéo từ giữa hình (mép trên có tay nắm h-n: kéo ở đó là đổi cỡ)
    // kéo lên trên-trái (hình mẫu nằm sát mép phải, mép dưới trang chiếu; ra ngoài trang thì tay nắm bị che, chuột cũng không bắt được)
    await swipe(ctx, page, b.x + b.w / 2, b.y + b.h / 2, b.x + b.w / 2 - 60, b.y + b.h / 2 - 40);
    const c = await info(page);
    expect.ok(Math.abs(c.x - b.x + 60) <= 3 && Math.abs(c.y - b.y + 40) <= 3, who + ': kéo ngón tay dời hình −60×−40: ' + (c.x - b.x) + '×' + (c.y - b.y));
    step(who + ': kéo tay nắm góc dưới phải → hình rộng và cao thêm');
    const h = await page.locator('.doc-host:not([hidden]) .sl-shape.sel .handle.h-se').boundingBox();
    await swipe(ctx, page, h.x + h.width / 2, h.y + h.height / 2, h.x + h.width / 2 + 50, h.y + h.height / 2 + 30);
    const d = await info(page);
    expect.ok(d.w - c.w >= 40 && d.h - c.h >= 20, who + ': đổi cỡ bằng tay nắm: ' + c.w + '×' + c.h + ' → ' + d.w + '×' + d.h);
    if (ff === 'tablet') {
      step('Màn trong: hai ngón trên hình (chụm phóng) → không kéo hình');
      const cdp = await ctx.newCDPSession(page);
      const cx = d.x + d.w / 2, cy = d.y + d.h / 2;
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: cx, y: cy }, { x: cx + 120, y: cy + 120 }] });
      for (let i = 1; i <= 6; i++) { await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: cx - 5 * i, y: cy - 5 * i }, { x: cx + 120 + 5 * i, y: cy + 120 + 5 * i }] }); await page.waitForTimeout(25); }
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
      await cdp.detach();
      await page.waitForTimeout(350);
      const e2 = await info(page);
      // hai ngón = chụm phóng tài liệu (vị trí trên màn đổi theo độ phóng) nhưng tọa độ hình trong trang chiếu không đổi
      expect.equal(e2.pos, d.pos, 'hai ngón không dời hình (tọa độ trong trang chiếu)');
    }
    await ctx.close();
  }
};
