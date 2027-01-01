/* 26/12/2026 – Samsung DeX: (1) thanh trạng thái sát đáy cửa sổ ở mọi cỡ giao diện; (2) đang mở tệp trên điện thoại rồi mới cắm màn hình:
   WebView giữ mật độ điểm ảnh cũ (2,625) trên màn mật độ 1 → giao diện vẫn vừa khít như khi mở mới; rút ra thì về như cũ, tài liệu còn nguyên. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  if (browser.browserType().name() !== 'chromium') { step('Chỉ có trên Android'); return; }
  const D = 2.625, W = 1920, H = 1080;
  const one = async (app) => {
    const ctx = await browser.newContext({ viewport: { width: 712, height: 829 }, isMobile: true, hasTouch: true, deviceScaleFactor: D });
    await ctx.addInitScript((d) => { window.__poMobile = true; window.__desk = false; window.__den = d; window.PoAndroid = { print() {}, takeIntentUri: () => null, isDesktopMode: () => window.__desk, density: () => window.__den }; }, D);
    const p = await ctx.newPage(); await p.goto(baseURL + '#' + app); await p.waitForSelector('.statusbar'); await p.waitForTimeout(600);
    const go = async (desk, w, h, den) => { await p.evaluate(([a, d]) => { window.__desk = a; window.__den = d; }, [desk, den]); await p.setViewportSize({ width: Math.round(w), height: Math.round(h) }); await p.evaluate(() => window.dispatchEvent(new Event('po-desk'))); await p.waitForTimeout(1500); };
    const st = () => p.evaluate(() => { const b = [...document.querySelectorAll('.statusbar')].find((x) => x.offsetParent).getBoundingClientRect(); return { ff: document.documentElement.dataset.ff, w: innerWidth, h: innerHeight, right: b.right, bottom: b.bottom }; });
    const flush = (s, n) => { expect.ok(Math.abs(s.bottom - s.h) <= 2 && Math.abs(s.right - s.w) <= 2, app + ' ' + n + ': thanh dưới sát đáy và vừa bề ngang ' + JSON.stringify(s)); };
    const s0 = await st(); flush(s0, 'màn trong');
    await go(true, W / D, H / D, 1);
    const s1 = await st(); expect.equal(s1.ff, 'desktop'); expect.ok(Math.abs(s1.w - W) < 8, app + ': bề rộng như mở mới trên DeX, ' + s1.w); flush(s1, 'DeX');
    if (app === 'writer') for (const ui of [90, 125]) {
      await p.evaluate((v) => { localStorage.setItem('poffice.uiScale', String(v)); window.dispatchEvent(new Event('po-desk')); }, ui); await p.waitForTimeout(400);
      const s = await st(); expect.ok(Math.abs(s.w - W / (ui / 100)) < 8, 'cỡ giao diện ' + ui + '%: ' + s.w); flush(s, ui + '%');
    }
    await p.evaluate(() => localStorage.setItem('poffice.uiScale', '100'));
    await go(false, 712, 829, D); expect.deepEqual(await st(), s0, app + ': rút màn hình ngoài thì về như cũ');
    await ctx.close();
  };
  for (const a of ['writer', 'sheet', 'slide']) { step('Cắm và rút màn hình DeX khi đang mở ' + a); await one(a); }
};
