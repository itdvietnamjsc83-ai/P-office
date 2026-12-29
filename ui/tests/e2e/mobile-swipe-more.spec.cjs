/* 29/12/2026 – tiếp mobile-swipe-pages: các chỗ khác dùng để lướt, sang trang bằng ngón tay (người dùng dặn rà hết).
   Writer: đề mục và kết quả tìm ở ngăn Dẫn hướng, Chế độ đọc, Nhiều trang, xem trước khi in. Slide: ngăn Chọn, trình chiếu, lưới mọi trang, chế độ người thuyết trình. Sheet: dải tên trang tính, xem ngắt trang. */
const { touch } = require('./lib/touch.cjs');
module.exports = async ({ browser, baseURL, expect, step }) => {
  if (browser.browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const H = '.doc-host:not([hidden]) ';
  for (const [ff, w, h] of [['phone', 384, 832], ['tablet', 816, 906]]) {
    const cx = await browser.newContext({ viewport: { width: w, height: h }, hasTouch: true, isMobile: true }), p = await cx.newPage(), errs = [];
    p.on('pageerror', (e) => errs.push(e.message)); await p.addInitScript(() => { window.__poMobile = true; Element.prototype.requestFullscreen = () => Promise.reject(new Error('thử')); }); // toàn màn hình của Chromium không giao diện chỉ nhận chạm trong vùng 800×600
    const who = ff === 'phone' ? 'Điện thoại' : 'Màn trong', { swipe, slides, open, cmd } = await touch({ cx, p, baseURL, expect, step, ff, who });
    await open('writer', '.body-ed');
    if (!(await p.locator(H + '.nav-pane').count())) await cmd('Xem', 'Dẫn hướng');
    await p.setViewportSize({ width: w, height: 420 }); await p.waitForTimeout(400);
    await p.evaluate(() => { const l = document.querySelector('.doc-host:not([hidden]) .nav-list'); l.style.flex = 'none'; l.style.height = '120px'; });
    await slides('Writer, Dẫn hướng › Đề mục', H + '.nav-list', 'button', () => document.querySelector('.doc-host:not([hidden]) .writer-scroll').scrollTop);
    await p.setViewportSize({ width: w, height: h });
    await open('writer', '.body-ed'); await cmd('Xem', 'Chế độ đọc'); await p.waitForTimeout(600);
    const at = () => p.evaluate(() => document.querySelector('.read-at')?.textContent), a = await at(); await swipe(w * 0.75, h * 0.5, -w * 0.5, 0); await p.waitForTimeout(500); const b = await at();
    expect.ok(a && b && a !== b, `${who} › Chế độ đọc: vuốt ngang phải sang màn (${a} → ${b})`); step(`${who} › Chế độ đọc: vuốt ngang sang màn sau (${b})`);
    await open('writer', '.body-ed'); if (!(await p.locator(H + '.nav-pane').count())) await cmd('Xem', 'Dẫn hướng');
    await p.locator(H + '.nav-pane input').first().fill('a'); await p.waitForSelector(H + '.nav-res button'); await p.waitForTimeout(500);
    await slides('Writer, Dẫn hướng › Kết quả', H + '.nav-res', 'button', () => document.querySelector('.doc-host:not([hidden]) .nav-res .on')?.textContent);
    await open('writer', '.body-ed'); await cmd('Xem', 'Nhiều trang'); await p.waitForTimeout(800);
    await slides('Writer, xem Nhiều trang', H + '.writer-scroll', '.sheet, .body-ed > *', null);
    await open('sheet', '.sheet-tabs'); await cmd('Xem', 'Xem ngắt trang'); await p.waitForTimeout(600);
    for (const ax of ['y', 'x']) await slides('Sheet, xem ngắt trang ' + (ax === 'y' ? 'dọc' : 'ngang'), await p.evaluate(() => { let e = document.querySelector('.doc-host:not([hidden]) .grid'); while (e && !/auto|scroll/.test(getComputedStyle(e).overflowY)) e = e.parentElement; e.setAttribute('data-sg', '1'); return '[data-sg]'; }), 'td', null, ax);
    await open('sheet', '.sheet-tabs');
    for (let i = 0; i < 12; i++) { await p.locator(H + '.sheet-tabs .add').first().evaluate((e) => e.click()); await p.waitForTimeout(60); }
    await slides('Sheet, dải tên trang tính', H + '.sheet-tabs', 'button:not(.add)', () => document.querySelector('.doc-host:not([hidden]) .sheet-tabs button.on')?.textContent, 'x');
    await open('slide', '.thumbs .thumb'); for (let i = 0; i < 24; i++) { await p.locator(H + '.thumb-add').evaluate((e) => e.click()); await p.waitForTimeout(40); }
    await p.evaluate((q) => [...document.querySelectorAll(q)].find((e) => e.querySelector('.sl-shape')).click(), H + '.thumbs .thumb'); await cmd('Xem', 'Ngăn Chọn'); await p.waitForSelector(H + '.sel-pane .sel-item');
    await p.evaluate((q) => { const e = document.querySelector(q); e.style.height = '190px'; e.style.maxHeight = '190px'; e.style.bottom = 'auto'; e.style.flex = 'none'; }, H + '.sel-pane');
    await slides('Slide, ngăn Vùng chọn', H + '.sel-pane', '.sel-item', () => document.querySelectorAll('.doc-host:not([hidden]) .sel-item.on').length); await cmd('Xem', 'Ngăn Chọn');
    await cmd('Trình chiếu', 'Từ đầu'); await p.waitForSelector('.show'); await p.waitForTimeout(800);
    const n = () => p.evaluate(() => (document.querySelector('.show .sl-foot.r')?.textContent ?? '') + '|' + document.querySelector('.show .slide').textContent.slice(0, 60)), pv = await p.locator('.show.presenter').count();
    const s0 = await n(); await swipe(w * 0.7, pv ? 200 : h * 0.5, -w * 0.45, 0); const s1 = await n(); expect.ok(s1 !== s0, `${who} › trình chiếu${pv ? ' (người thuyết trình)' : ''}: vuốt trái phải sang trang sau: ${s0} → ${s1}`);
    await swipe(w * 0.3, pv ? 200 : h * 0.5, w * 0.45, 0); expect.equal(await n(), s0, who + ' › trình chiếu: vuốt phải về trang trước'); step(`${who} › trình chiếu: vuốt ngang chuyển trang${pv ? ' (chế độ người thuyết trình)' : ''}`);
    await p.keyboard.press('g'); await p.waitForSelector('.show-grid'); await p.waitForTimeout(300);
    await slides('lưới mọi trang khi trình chiếu', '.show-grid', '.slide-box', () => document.querySelectorAll('.show-grid .sg-item.on').length);
    const g0 = await n(); await swipe(w * 0.7, h * 0.5, -w * 0.45, 0); expect.ok(await p.locator('.show-grid').count(), 'lưới còn mở'); expect.equal(await n(), g0, who + ' › lưới: vuốt ngang không đổi trang đang chiếu');
    for (const app of ['writer', 'slide']) {
      await open(app, app === 'writer' ? '.body-ed' : '.thumbs .thumb'); if (app === 'slide') for (let i = 0; i < 6; i++) await p.locator(H + '.thumb-add').evaluate((e) => e.click());
      await p.keyboard.press('Control+p'); await p.waitForSelector('.print-preview'); await p.waitForTimeout(1200);
      const box = await p.evaluate(() => { let e = document.querySelector('.print-preview'); const all = [e, ...e.querySelectorAll('*')]; for (let x = e.parentElement; x; x = x.parentElement) all.push(x); const s = all.find((x) => /auto|scroll/.test(getComputedStyle(x).overflowY) && x.scrollHeight > x.clientHeight + 40); if (!s) return ''; s.setAttribute('data-sw', '1'); return '[data-sw]'; });
      expect.ok(box, who + ' › xem trước khi in của ' + app + ': có khung cuộn'); 
      const top = () => p.evaluate(() => document.querySelector('[data-sw]').scrollTop); await p.evaluate(() => document.querySelector('.print-preview :is(.po-page, .slide-box, .pp-pages)').scrollIntoView({ block: 'start' })); await p.waitForTimeout(200);
      const c = await p.evaluate(() => { const r = document.querySelector('.print-preview :is(.po-page, .slide-box)').getBoundingClientRect(), b = document.querySelector('[data-sw]').getBoundingClientRect(), y0 = Math.max(r.top, b.top, 0), y1 = Math.min(r.bottom, b.bottom, innerHeight); return { x: (Math.max(r.left, 0) + Math.min(r.right, innerWidth)) / 2, y: (y0 + y1) / 2 }; });
      const on = await p.evaluate(([x, y]) => !!document.elementFromPoint(x, y)?.closest('.print-preview'), [c.x, c.y]), t0 = await top(); expect.ok(on, who + ' › ngón đặt trên trang xem trước của ' + app + JSON.stringify(c));
      const back = await p.evaluate(() => { const b = document.querySelector('[data-sw]'); return b.scrollTop + b.clientHeight > b.scrollHeight - 60; }); await swipe(c.x, c.y, 0, back ? 150 : -150); expect.ok(Math.abs((await top()) - t0) > 50, `${who} › xem trước khi in của ${app}: vuốt trên trang phải lướt`); step(`${who} › xem trước khi in của ${app}: vuốt trên trang thì lướt`);
    }
    expect.equal(errs.join(' | '), '', who + ': lỗi trên trang'); await cx.close();
  }
};
