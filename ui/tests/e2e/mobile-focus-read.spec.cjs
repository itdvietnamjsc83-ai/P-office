/* 29/12/2026 – Chế độ tập trung trên máy cảm ứng chỉ để đọc (kế hoạch 3.30): màn hình chỉ có trang và nút Thoát; vuốt, chụm hai ngón vẫn chạy,
   chạm vào trang không đặt con trỏ, không gọi bàn phím, không mở menu; trang vẽ cả dưới vùng giờ, pin của Android. */
const { join } = require('node:path');
const F = join(__dirname, '../fixtures/compat/d08_cong_van_nd30.docx');
module.exports = async ({ page, baseURL, expect, step }) => {
  const cx = await page.context().browser().newContext({ hasTouch: true, isMobile: true, viewport: { width: 832, height: 384 }, deviceScaleFactor: process.env.SHOT ? 2 : 1 }); const p = await cx.newPage(); p.setDefaultTimeout(15000);
  await p.addInitScript(() => {
    window.__poMobile = true; window.__im = [];
    // như MainActivity.immersive: báo lại phần trang nằm dưới vùng giờ, pin (24) và thanh điều hướng (16)
    window.PoAndroid = { keyboard: () => {}, takeIntentUri: () => null, immersive: (on, light) => { window.__im.push([on, light]); const s = document.documentElement.style; if (on) { s.setProperty('--in-top', '24px'); s.setProperty('--in-bottom', '16px'); } else { s.removeProperty('--in-top'); s.removeProperty('--in-bottom'); } } };
  });
  const st = () => p.evaluate(() => {
    const r = (q) => { const e = [...document.querySelectorAll(q)].find((x) => x.offsetWidth); if (!e) return null; const b = e.getBoundingClientRect(); return [Math.round(b.top), Math.round(b.bottom)]; };
    const sc = [...document.querySelectorAll('.writer-scroll')].find((x) => x.offsetWidth), b = sc.getBoundingClientRect();
    return { tabs: r('.doc-tabs'), sbar: r('.statusbar'), up: r('.zen-b.top'), down: r('.zen-b.bot'), exit: r('.focus-bar'), kb: r('.kb-fab button'), view: [Math.round(b.top), Math.round(b.bottom)], page: Math.round(sc.querySelector('.doc').getBoundingClientRect().top), im: window.__im.at(-1) ?? null };
  });
  const shot = async (n) => { if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}-${n}.png` }); };
  await p.goto(baseURL + '?ff=tablet'); await p.waitForSelector('button.launch.open');
  const [fc] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').first().click()]); await fc.setFiles(F); await p.waitForTimeout(1500);
  const s0 = await st(); expect.ok(s0.tabs && s0.sbar && !s0.up, 'bình thường: hai thanh hiện đủ ' + JSON.stringify(s0));

  const cdp = await cx.newCDPSession(p);
  const touch = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts.map(([x, y], id) => ({ x, y, id })) });
  const scroll = () => p.evaluate(() => [...document.querySelectorAll('.writer-scroll')].find((x) => x.offsetWidth).scrollTop);
  const docW = () => p.evaluate(() => Math.round([...document.querySelectorAll('.writer-scroll')].find((x) => x.offsetWidth).querySelector('.doc').getBoundingClientRect().width));
  const only = (a) => [a.tabs, a.sbar, a.up, a.down, a.kb];

  step('Đang có con trỏ và mở khóa bàn phím rồi vào tập trung: chỉ còn trang và nút Thoát, trang dùng hết chiều cao màn hình');
  await p.locator('.body-ed p', { hasText: 'Kính gửi' }).first().tap(); await p.locator('.kb-fab button').tap(); await p.waitForTimeout(200);
  await p.locator('.statusbar button[title="Tập trung"]:visible').tap(); await p.waitForTimeout(400);
  const a = await st(); await shot('1');
  expect.deepEqual([...only(a), a.view, a.im], [null, null, null, null, null, [0, 384], [true, true]], JSON.stringify(a));
  expect.ok(a.exit && a.exit[0] >= 24, 'nút Thoát không nằm dưới vùng giờ, pin ' + JSON.stringify(a));
  const shown = await p.evaluate(() => [...document.querySelectorAll('button')].filter((b) => b.offsetWidth && b.getBoundingClientRect().height).map((b) => b.textContent.trim()));
  expect.deepEqual(shown, ['Thoát'], 'không còn nút nào khác');

  step('Vuốt để cuộn, trang chạy qua vùng giờ, pin');
  await touch('touchStart', [[400, 300]]); for (let y = 280; y >= 60; y -= 20) await touch('touchMove', [[400, y]]); await touch('touchEnd', []); await p.waitForTimeout(500);
  expect.ok(await scroll() > 120, 'cuộn được ' + await scroll()); expect.ok((await st()).page < 0); await shot('2');

  step('Chạm, chạm đúp, chạm giữ vào chữ: không con trỏ, không bôi đen, không menu, không thanh nào hiện lại');
  const text0 = await p.locator('.body-ed').first().innerText();
  await p.touchscreen.tap(400, 220); await p.waitForTimeout(500); await p.touchscreen.tap(400, 220); await p.touchscreen.tap(400, 220); await p.waitForTimeout(300);
  await touch('touchStart', [[380, 200]]); await p.waitForTimeout(1700); await touch('touchEnd', []); await p.waitForTimeout(200);
  await p.mouse.click(400, 200, { button: 'right' }); await p.keyboard.type('zq'); await p.waitForTimeout(200);
  const r = await p.evaluate(() => ({ edit: document.activeElement.isContentEditable, sel: String(getSelection()), menu: !!document.querySelector('.pop-menu, .ctx-menu, [role="menu"]'), h: [...document.querySelectorAll('.sel-h')].some((x) => x.offsetWidth) }));
  expect.deepEqual(r, { edit: false, sel: '', menu: false, h: false }); expect.equal(await p.locator('.body-ed').first().innerText(), text0);
  expect.deepEqual(only(await st()), [null, null, null, null, null]);

  step('Chụm hai ngón: phóng to rồi thu nhỏ trang');
  const pinch = async (from, to) => { await touch('touchStart', [[400 - from, 200], [400 + from, 200]]); for (let i = 1; i <= 8; i++) { const d = from + ((to - from) * i) / 8; await touch('touchMove', [[400 - d, 200], [400 + d, 200]]); } await touch('touchEnd', []); await p.waitForTimeout(400); };
  const w0 = await docW(); await pinch(60, 120); const w1 = await docW(); expect.ok(w1 > w0 * 1.5, `phóng to ${w0} → ${w1}`); await shot('3');
  await pinch(160, 60); const w2 = await docW(); expect.ok(w2 < w1 * 0.6, `thu nhỏ ${w1} → ${w2}`);
  await p.touchscreen.tap(400, 200); await p.waitForTimeout(300); expect.deepEqual(only(await st()), [null, null, null, null, null]); expect.equal(await p.evaluate(() => document.activeElement.isContentEditable), false);

  step('Xoay dọc vẫn chỉ có nút Thoát; Thoát trả về đủ các thanh và soạn được');
  await p.setViewportSize({ width: 384, height: 832 }); await p.waitForTimeout(400);
  let s = await st(); expect.deepEqual([...only(s), s.view], [null, null, null, null, null, [0, 832]], 'dọc ' + JSON.stringify(s)); expect.ok(s.exit);
  await p.setViewportSize({ width: 832, height: 384 }); await p.waitForTimeout(400);
  await p.locator('.focus-bar button').tap(); await p.waitForTimeout(400);
  s = await st(); expect.ok(s.im[0] === false && s.kb, 'thoát ' + JSON.stringify(s)); expect.deepEqual([s.tabs, s.sbar, s.view], [s0.tabs, s0.sbar, s0.view]);
  await p.locator('.body-ed p').nth(1).tap(); await p.waitForTimeout(300); expect.equal(await p.evaluate(() => document.activeElement.isContentEditable), true, 'đặt lại được con trỏ');

  step('Mọi màn hình (yêu cầu 29/12): màn ngoài dọc, ngang; màn trong dọc, ngang; gập nửa máy – vào từ thẻ Xem, chỉ còn Thoát, cuộn và phóng được');
  for (const [name, w, h, q] of [['ngoai-doc', 384, 832, ''], ['ngoai-ngang', 832, 384, ''], ['trong-doc', 816, 906, ''], ['trong-ngang', 906, 816, ''], ['gap-nua', 816, 906, '&posture=half']]) {
    await p.setViewportSize({ width: w, height: h }); await p.goto(baseURL + '?ff=' + (w < 600 ? 'phone' : 'tablet') + q); await p.waitForSelector('button.launch.open');
    const [f2] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').first().click()]); await f2.setFiles(F); await p.waitForTimeout(1500);
    await p.locator(w < 600 ? '.m-tabs button:visible' : '.t-tabs button:visible', { hasText: /^Xem$/ }).tap(); await p.waitForTimeout(300);
    await p.locator('.m-sheet button:visible, .t-bar button:visible', { hasText: 'Tập trung' }).first().tap(); await p.waitForTimeout(500);
    const z = await st(); expect.deepEqual([...only(z), z.view], [null, null, null, null, null, [0, h]], name + ' ' + JSON.stringify(z));
    expect.deepEqual(await p.evaluate(() => [...document.querySelectorAll('button')].filter((b) => b.offsetWidth && b.getBoundingClientRect().height).map((b) => b.textContent.trim())), ['Thoát'], name);
    const x = w / 2, y0 = h * 0.75, w3 = await docW();
    await touch('touchStart', [[x, y0]]); for (let i = 1; i <= 10; i++) await touch('touchMove', [[x, y0 - i * 20]]); await touch('touchEnd', []); await p.waitForTimeout(400); expect.ok(await scroll() > 80, name + ' cuộn ' + await scroll()); await shot(name);
    await touch('touchStart', [[x - 50, 200], [x + 50, 200]]); for (let i = 1; i <= 8; i++) await touch('touchMove', [[x - 50 - i * 9, 200], [x + 50 + i * 9, 200]]); await touch('touchEnd', []); await p.waitForTimeout(400); expect.ok(await docW() > w3 * 1.4, name + ' phóng');
    await p.touchscreen.tap(x, 220); await p.waitForTimeout(200); expect.equal(await p.evaluate(() => document.activeElement.isContentEditable), false, name);
    await p.locator('.focus-bar button').tap(); await p.waitForTimeout(400); expect.ok((await st()).tabs, name + ' thoát');
  }
  await cx.close();
};
