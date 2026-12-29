/* 29/12/2026 – Chế độ tập trung trên điện thoại xoay ngang (kế hoạch 3.29): hàng thẻ tệp và thanh trạng thái thu thành hai nút, chạm nút thì hiện
   đè lên trang, chạm vào nội dung thì thu lại; trang vẽ cả dưới vùng giờ, pin của Android. */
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

  step('Vào chế độ tập trung: hai thanh mất, trang dùng hết chiều cao màn hình kể cả vùng giờ, pin');
  await p.locator('.statusbar button[title="Tập trung"]:visible').tap(); await p.waitForTimeout(400);
  const a = await st(); await shot('1');
  expect.deepEqual([a.tabs, a.sbar, a.exit, a.kb, a.view, a.im], [null, null, null, null, [0, 384], [true, true]], JSON.stringify(a));
  expect.ok(a.up[0] >= 24 && a.down[1] <= 384 - 16, 'hai nút không nằm dưới vùng giờ, pin ' + JSON.stringify(a));
  expect.ok(a.page >= 24, 'mép trên trang đầu không bị giờ, pin che khi chưa cuộn ' + a.page);
  await p.evaluate(() => { [...document.querySelectorAll('.writer-scroll')].find((x) => x.offsetWidth).scrollTop = 300; }); await p.waitForTimeout(150);
  const y1 = await st(); expect.ok(y1.page < 0, 'cuộn thì văn bản chạy qua vùng giờ, pin');

  step('Nút trên: hàng thẻ tệp hiện đè lên trang, chữ đứng yên; chạm nội dung thì thu lại, bàn phím vẫn khóa');
  await p.locator('.zen-b.top').tap(); await p.waitForTimeout(150);
  let s = await st(); await shot('2');
  expect.ok(s.tabs && s.tabs[0] === 0 && s.exit && s.exit[0] >= s.tabs[1] && !s.up && s.down && !s.sbar && s.kb, JSON.stringify(s));
  expect.ok(s.kb[1] <= s.down[0], 'nút bàn phím không đè nút dưới ' + JSON.stringify(s));
  expect.deepEqual([s.view, s.page], [y1.view, y1.page], 'trang không bị đẩy');
  await p.touchscreen.tap(400, 220); await p.waitForTimeout(200);
  s = await st(); expect.ok(!s.tabs && !s.exit && s.up && s.page === y1.page, JSON.stringify(s));
  const m = await p.evaluate(() => document.activeElement.isContentEditable ? document.activeElement.getAttribute('inputmode') : 'none'); expect.equal(m, 'none', 'chạm nội dung không gọi bàn phím');

  step('Nút dưới: thanh trạng thái hiện, chạm nội dung thì thu lại');
  await p.locator('.zen-b.bot').tap(); await p.waitForTimeout(150);
  s = await st(); await shot('3'); expect.ok(s.sbar && s.sbar[1] === 384 && !s.down && s.up && !s.tabs && s.page === y1.page && s.kb[1] <= s.sbar[0], JSON.stringify(s));
  await p.touchscreen.tap(400, 180); await p.waitForTimeout(200);
  s = await st(); expect.ok(!s.sbar && s.down, JSON.stringify(s));

  step('Xoay dọc vẫn đủ chỗ; sang Trang chủ thì hết tập trung, quay lại thì có lại; Thoát trả về như cũ');
  await p.setViewportSize({ width: 384, height: 832 }); await p.waitForTimeout(400);
  s = await st(); expect.ok(!s.tabs && !s.sbar && s.up && !s.down && s.view[0] === 0, 'dọc ' + JSON.stringify(s));
  await p.setViewportSize({ width: 832, height: 384 }); await p.waitForTimeout(400);
  await p.locator('.zen-b.top').tap(); await p.locator('.doc-tab.home').tap(); await p.waitForTimeout(300);
  expect.deepEqual(await p.evaluate(() => [document.documentElement.dataset.zen ?? null, window.__im.at(-1)[0], !!document.querySelector('.doc-tabs').offsetWidth]), [null, false, true]);
  await p.locator('.doc-tab:not(.home)').first().tap(); await p.waitForTimeout(300);
  s = await st(); expect.ok(!s.tabs && s.up && s.im[0], 'quay lại tệp ' + JSON.stringify(s));
  await p.locator('.zen-b.top').tap(); await p.locator('.focus-bar button').tap(); await p.waitForTimeout(400);
  s = await st(); expect.ok(s.tabs && s.sbar && !s.up && !s.down && s.im[0] === false, 'thoát ' + JSON.stringify(s));
  expect.deepEqual([s.tabs, s.sbar, s.view], [s0.tabs, s0.sbar, s0.view]);
  await cx.close();
};
