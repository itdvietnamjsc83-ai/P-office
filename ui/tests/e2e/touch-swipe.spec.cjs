/* 29/12/2026 – máy tính có màn hình cảm ứng (P16): vuốt ngay trên trang thu nhỏ, Sắp xếp trang, Dẫn hướng thì lướt và KHÔNG đổi trang chọn; chạm thì chọn;
   vuốt trên trang chiếu đang soạn và khi trình chiếu là sang trang; chuột vẫn kéo đổi thứ tự. Bản di động canh riêng ở mobile-swipe-*. */
const { touch } = require('./lib/touch.cjs');
module.exports = async ({ browser, baseURL, expect, step }) => {
  if (browser.browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const H = '.doc-host:not([hidden]) ', w = 1280, h = 760, who = 'Máy tính cảm ứng', ff = 'desktop';
  const cx = await browser.newContext({ viewport: { width: w, height: h }, hasTouch: true }), p = await cx.newPage(), errs = [];
  p.on('pageerror', (e) => errs.push(e.message)); await p.addInitScript(() => { Element.prototype.requestFullscreen = () => Promise.reject(new Error('thử')); });
  const { swipe, slides, open, cmd } = await touch({ cx, p, baseURL, expect, step, ff, who });
  const curSlide = () => [...document.querySelectorAll('.doc-host:not([hidden]) :is(.thumbs, .sorter) .thumb')].findIndex((e) => e.classList.contains('on'));
  const at = () => p.evaluate(curSlide);
  await open('slide', '.thumbs .thumb');
  await p.locator(H + '.thumbs .thumb').last().evaluate((e) => e.click()); await p.waitForTimeout(200);
  for (let i = 0; i < 24; i++) { await p.locator(H + '.thumb-add').evaluate((e) => e.click()); await p.waitForTimeout(60); }
  await p.locator(H + '.thumbs .thumb').first().evaluate((e) => e.click()); await p.waitForTimeout(400);
  await slides('ngăn trang chiếu, trên trang', H + '.thumbs', '.slide-box', curSlide);
  await slides('ngăn trang chiếu, trên hình', H + '.thumbs', '.sl-shape', curSlide);
  await p.evaluate((q) => { document.querySelector(q).scrollTop = 0; }, H + '.thumbs'); await p.waitForTimeout(200);
  await p.locator(H + '.thumbs .thumb').nth(1).tap(); await p.waitForTimeout(400); expect.equal(await at(), 1, 'chạm thì chọn trang 2');
  step('trang đang soạn: vuốt lên, sang trái là trang sau; vuốt xuống, sang phải là trang trước');
  const st = await p.locator(H + '.slide-stage .slide-box').first().boundingBox(), mx = st.x + st.width / 2, my = st.y + st.height * 0.6;
  const pos = () => p.evaluate(() => [...document.querySelectorAll('.doc-host:not([hidden]) .slide-stage .sl-shape')].map((e) => e.style.left + e.style.top).join()), p0 = await pos();
  for (const [dx, dy, to, n] of [[0, -110, 2, 'lên'], [-110, 0, 3, 'sang trái'], [0, 110, 2, 'xuống'], [110, 0, 1, 'sang phải'], [0, -20, 1, 'nhích nhẹ']]) { await swipe(mx, my, dx, dy); expect.equal(await at(), to, 'vuốt ' + n); }
  expect.equal(await pos(), p0, 'vuốt không làm xê dịch hình');
  await cmd('Xem', 'Sắp xếp trang'); await slides('Sắp xếp trang', H + '.sorter', '.slide-box', curSlide); await slides('Sắp xếp trang, trên hình', H + '.sorter', '.sl-shape', curSlide);
  await p.evaluate((q) => { document.querySelector(q).scrollTop = 0; }, H + '.sorter'); await p.waitForTimeout(200); await p.locator(H + '.sorter .thumb').first().tap(); await p.waitForTimeout(300); expect.equal(await at(), 0, 'chạm chọn trang ở Sắp xếp trang');
  await open('slide', '.thumbs .thumb'); for (let i = 0; i < 24; i++) { await p.locator(H + '.thumb-add').evaluate((e) => e.click()); await p.waitForTimeout(40); }
  await cmd('Trình chiếu', 'Từ đầu'); await p.waitForSelector('.show'); await p.waitForTimeout(800);
  const n = () => p.evaluate(() => (document.querySelector('.show .sl-foot.r')?.textContent ?? '') + '|' + document.querySelector('.show .slide').textContent.slice(0, 60));
  const s0 = await n(); await swipe(w * 0.55, 300, -w * 0.3, 0); const s1 = await n(); expect.ok(s1 !== s0, `trình chiếu: vuốt trái sang trang sau (${s0} → ${s1})`);
  await swipe(w * 0.25, 300, w * 0.3, 0); expect.equal(await n(), s0, 'trình chiếu: vuốt phải về trang trước'); step('trình chiếu: vuốt ngang chuyển trang');
  await p.keyboard.press('g'); await p.waitForSelector('.show-grid'); await p.waitForTimeout(300); await slides('lưới mọi trang khi trình chiếu', '.show-grid', '.slide-box', () => document.querySelectorAll('.show-grid .sg-item.on').length);
  await open('writer', '.body-ed'); if (!(await p.locator(H + '.nav-pane').count())) await cmd('Xem', 'Dẫn hướng');
  await p.locator(H + '.nav-pane button:text-is("Trang")').first().evaluate((e) => e.click()); await p.setViewportSize({ width: w, height: 620 }); await p.waitForTimeout(1300);
  await slides('Writer, Dẫn hướng › Trang', H + '.nav-pages', '.np-box', () => document.querySelector('.doc-host:not([hidden]) .np-page.on')?.dataset.k);
  await open('sheet', '.sheet-tabs'); for (let i = 0; i < 20; i++) { await p.locator(H + '.sheet-tabs .add').first().evaluate((e) => e.click()); await p.waitForTimeout(40); }
  await slides('Sheet, dải tên trang tính', H + '.sheet-tabs', 'button:not(.add)', () => document.querySelector('.doc-host:not([hidden]) .sheet-tabs button.on')?.textContent, 'x');
  expect.equal(errs.join(' | '), '', 'lỗi trên trang'); await cx.close();
  step('chuột: kéo trang thu nhỏ vẫn đổi được thứ tự');
  const c2 = await browser.newContext({ viewport: { width: 1280, height: 800 } }), q = await c2.newPage(); await q.goto(baseURL + '#slide'); await q.waitForSelector(H + '.thumbs .thumb'); await q.waitForTimeout(600);
  const txt = () => q.$$eval(H + '.thumbs .thumb .slide', (l) => l.map((e) => e.textContent.slice(0, 40))), a = await txt(); expect.ok(a[0] !== a[1]);
  await q.locator(H + '.thumbs .thumb').first().dragTo(q.locator(H + '.thumbs .thumb').nth(1), { targetPosition: { x: 60, y: 90 } }); await q.waitForTimeout(400); expect.equal((await txt())[1], a[0], 'trang 1 xuống sau trang 2'); await c2.close();
};
