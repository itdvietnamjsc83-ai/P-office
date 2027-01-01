/* 29/12/2026 – người dùng: ở ngăn trang thu nhỏ và Sắp xếp trang phải vuốt vào khoảng trống bên cạnh mới lướt được, vuốt ngay trên trang thì không.
   Lỗi: hình trong trang thu nhỏ bị coi là hình đang soạn (touch-action: none, installTouchDrag chặn cuộn). Canh mọi chỗ dùng để lướt, chọn trang:
   vuốt trên nội dung thì cuộn và KHÔNG đổi trang đang chọn; chạm thì chọn. Trên trang chiếu đang soạn, vuốt là sang trang. Chuột vẫn kéo đổi thứ tự. */
const { touch } = require('./lib/touch.cjs');
module.exports = async ({ browser, baseURL, expect, step }) => {
  if (browser.browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const H = '.doc-host:not([hidden]) ';
  for (const [ff, w, h] of [['phone', 384, 832], ['tablet', 816, 906], ['desktop', 1280, 760]]) {
    const cx = await browser.newContext({ viewport: { width: w, height: h }, hasTouch: true, isMobile: ff !== 'desktop' }), p = await cx.newPage(), errs = [];
    p.on('pageerror', (e) => errs.push(e.message)); await p.addInitScript(() => { window.__poMobile = true; });
    const who = { phone: 'Điện thoại', tablet: 'Màn trong', desktop: 'DeX' }[ff];
    const { swipe, slides, open, cmd } = await touch({ cx, p, baseURL, expect, step, ff, who });
    const curSlide = () => [...document.querySelectorAll('.doc-host:not([hidden]) :is(.thumbs, .sorter) .thumb')].findIndex((e) => e.classList.contains('on'));
    await open('slide', '.thumbs .thumb');
    // đủ trang để lướt, trang 1 và 2 có hình
    await p.locator(H + '.thumbs .thumb').last().evaluate((e) => e.click()); await p.waitForTimeout(200);
    for (let i = 0; i < 24; i++) { await p.locator(H + '.thumb-add').evaluate((e) => e.click()); await p.waitForTimeout(80); }
    await p.locator(H + '.thumbs .thumb').first().evaluate((e) => e.click()); await p.waitForTimeout(400);
    await slides('ngăn trang chiếu, trên trang', H + '.thumbs', '.slide-box', curSlide, ff === 'phone' ? 'x' : 'y');
    if (ff !== 'phone') await slides('ngăn trang chiếu, trên hình', H + '.thumbs', '.sl-shape', curSlide, ff === 'phone' ? 'x' : 'y');
    await p.evaluate((q) => { document.querySelector(q).scrollTop = 0; document.querySelector(q).scrollLeft = 0; }, H + '.thumbs'); await p.waitForTimeout(200);
    await p.locator(H + '.thumbs .thumb').nth(1).tap(); await p.waitForTimeout(400); expect.equal(await p.evaluate(curSlide), 1, who + ': chạm thì chọn trang 2');
    step(who + ' › trang đang soạn: vuốt lên, sang trái là trang sau; vuốt xuống, sang phải là trang trước');
    const st = await p.locator(H + '.slide-stage .slide-box').first().boundingBox(), mx = st.x + st.width / 2, my = st.y + st.height * 0.6;
    for (const [dx, dy, to, n] of [[0, -110, 2, 'lên'], [-110, 0, 3, 'sang trái'], [0, 110, 2, 'xuống'], [110, 0, 1, 'sang phải'], [0, -20, 1, 'nhích nhẹ']]) { await swipe(mx, my, dx, dy); expect.equal(await p.evaluate(curSlide), to, `${who}: vuốt ${n}`); }
    step(who + ' › hình chưa chọn: vuốt không làm xê dịch hình; hình đang chọn: kéo là dời hình, không sang trang');
    const pos = () => p.evaluate(() => [...document.querySelectorAll('.doc-host:not([hidden]) .slide-stage .sl-shape')].map((e) => e.style.left + e.style.top).join());
    const box = await p.locator(H + '.slide-stage .sl-shape').first().boundingBox(), p0 = await pos(), hx = box.x + box.width / 2, hy = box.y + box.height / 2;
    await swipe(hx, hy, 0, -110); expect.equal(await p.evaluate(curSlide), 2, who + ': vuốt trên hình chưa chọn là sang trang'); await swipe(mx, my, 0, 110); expect.equal(await pos(), p0, who + ': hình chưa chọn đứng yên');
    if (ff !== 'desktop') { await p.touchscreen.tap(hx, hy); await p.waitForTimeout(400); await swipe(hx, hy, -60, -50); expect.equal(await p.evaluate(curSlide), 1, who + ': kéo hình đang chọn không sang trang'); expect.ok((await pos()) !== p0, who + ': hình đang chọn đi theo ngón tay'); }
    else { // bàn di chuột: như chuột, kéo ngay hình chưa chọn, không sang trang
      await p.evaluate(() => { window.PoAndroid = { ...window.PoAndroid, fromPad: () => true }; }); await swipe(hx, hy, -60, -70); expect.equal(await p.evaluate(curSlide), 1, 'DeX, bàn di chuột: kéo hình không sang trang'); expect.ok((await pos()) !== p0, 'DeX, bàn di chuột: hình đi theo');
      await p.evaluate(() => { window.PoAndroid = { ...window.PoAndroid, fromPad: () => false }; });
    }
    await cmd('Xem', 'Sắp xếp trang'); await slides('Sắp xếp trang', H + '.sorter', '.slide-box', curSlide); await slides('Sắp xếp trang, trên hình', H + '.sorter', '.sl-shape', curSlide);
    await p.evaluate((q) => { document.querySelector(q).scrollTop = 0; }, H + '.sorter'); await p.waitForTimeout(200); await p.locator(H + '.sorter .thumb').first().tap(); await p.waitForTimeout(300); expect.equal(await p.evaluate(curSlide), 0, who + ': chạm chọn trang ở Sắp xếp trang');
    await cmd('Xem', /Slide Master|Trang chiếu cái|Bản cái/); if (ff !== 'phone') await slides('ngăn Trang chiếu cái', H + '.master-pane', '.slide-box', () => [...document.querySelectorAll('.doc-host:not([hidden]) .mthumb')].findIndex((e) => e.classList.contains('on')));
    await open('writer', '.body-ed');
    if (!(await p.locator(H + '.nav-pane').count())) await cmd('Xem', 'Dẫn hướng');
    await p.locator(H + '.nav-pane button:text-is("Trang")').first().evaluate((e) => e.click()); await p.waitForTimeout(1200);
    const curPage = () => document.querySelector('.doc-host:not([hidden]) .np-page.on')?.dataset.k;
    await p.setViewportSize({ width: w, height: 620 }); await p.waitForTimeout(300);
    await slides('Writer, Dẫn hướng › Trang', H + '.nav-pages', '.np-box', curPage);
    expect.equal(errs.join(' | '), '', who + ': lỗi trên trang'); await cx.close();
  }
  step('Máy tính, chuột: kéo trang thu nhỏ vẫn đổi được thứ tự');
  const cx = await browser.newContext({ viewport: { width: 1280, height: 800 } }), p = await cx.newPage(); await p.goto(baseURL + '?ff=desktop#slide'); await p.waitForSelector(H + '.thumbs .thumb'); await p.waitForTimeout(600);
  const txt = () => p.$$eval(H + '.thumbs .thumb .slide', (l) => l.map((e) => e.textContent.slice(0, 40))), a = await txt(); expect.ok(a[0] !== a[1]);
  await p.locator(H + '.thumbs .thumb').first().dragTo(p.locator(H + '.thumbs .thumb').nth(1), { targetPosition: { x: 60, y: 90 } }); await p.waitForTimeout(400); const z = await txt(); expect.equal(z[1], a[0], 'trang 1 xuống sau trang 2'); await cx.close();
};
