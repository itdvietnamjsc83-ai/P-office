/* Đồ dùng chung cho các kịch bản chế độ tập trung (mobile-focus-slide, mobile-focus-sheet, mobile-focus-pages). */
const { join } = require('node:path');
const F = (f) => (f.startsWith('/') ? f : join(__dirname, '../../fixtures/compat', f));
exports.SCR = [['ngoai-doc', 384, 832, ''], ['ngoai-ngang', 832, 384, ''], ['trong-doc', 712, 829, ''], ['trong-ngang', 906, 816, ''], ['gap-nua', 816, 906, '&posture=half']];
exports.kit = async ({ page, baseURL }) => {
  const cx = await page.context().browser().newContext({ hasTouch: true, isMobile: true, viewport: { width: 384, height: 832 } }), p = await cx.newPage(), errs = [];
  p.setDefaultTimeout(15000); p.on('pageerror', (e) => errs.push(e.message));
  await p.addInitScript(() => { window.__poMobile = true; window.__im = [];
    window.PoAndroid = { keyboard: () => {}, takeIntentUri: () => null, immersive: (on, light) => { window.__im.push([on, light]); const s = document.documentElement.style; if (on) { s.setProperty('--in-top', '24px'); s.setProperty('--in-bottom', '16px'); } else { s.removeProperty('--in-top'); s.removeProperty('--in-bottom'); } } }; });
  const H = '.doc-host:not([hidden]) ', cdp = await cx.newCDPSession(p);
  const T = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts.map(([x, y], id) => ({ x, y, id })) });
  const drag = async (x0, y0, x1, y1, n = 10, up = true) => { await T('touchStart', [[x0, y0]]); for (let i = 1; i <= n; i++) { await T('touchMove', [[x0 + ((x1 - x0) * i) / n, y0 + ((y1 - y0) * i) / n]]); await p.waitForTimeout(12); } if (up) { await T('touchEnd', []); await p.waitForTimeout(350); } };
  const pinch = async (x, y, a, b) => { await T('touchStart', [[x - a, y], [x + a, y]]); for (let i = 1; i <= 8; i++) { const d = a + ((b - a) * i) / 8; await T('touchMove', [[x - d, y], [x + d, y]]); await p.waitForTimeout(12); } await T('touchEnd', []); await p.waitForTimeout(350); };
  const shot = async (n) => { if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}/${n}.png` }); };
  const open = async (w, h, q, f) => {
    await p.setViewportSize({ width: w, height: h }); await p.goto(baseURL + '?ff=' + (w < 600 ? 'phone' : 'tablet') + q); await p.waitForSelector('button.launch.open');
    const [fc] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').first().click()]); await fc.setFiles(F(f)); await p.waitForTimeout(1200);
  };
  const enter = async (w) => { // vào từ thẻ Xem bằng ngón tay như người dùng
    await p.locator(w < 600 ? '.m-tabs button:visible' : '.t-tabs button:visible', { hasText: /^Xem$/ }).tap(); await p.waitForTimeout(300);
    const b = p.locator('.m-sheet button:visible, .t-bar button:visible, .t-dock button:visible', { hasText: 'Tập trung' }).first(); await b.scrollIntoViewIfNeeded(); await b.tap(); await p.waitForTimeout(400);
  };
  const btns = () => p.evaluate(() => [...document.querySelectorAll('button, input, textarea, select')].filter((b) => { const r = b.getBoundingClientRect(), c = getComputedStyle(b); if (!r.width || !r.height || c.visibility === 'hidden') return false; const e = document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2); return !!e && (b.contains(e) || e.contains(b) && b.closest('.focus-bar')); }).map((b) => b.textContent.trim() || b.title || b.className));
  const sld = () => p.evaluate(() => { const s = document.querySelector('.doc-host:not([hidden]) .pg-slider'); if (!s) return null; const t = s.querySelector('.pg-thumb').getBoundingClientRect(); return { on: s.classList.contains('on'), x: t.left + t.width / 2, y: t.top + t.height / 2, top: t.top, bottom: t.bottom, right: t.right, lab: s.querySelector('.pg-lab')?.textContent ?? '' }; });

  return { cx, p, errs, H, T, drag, pinch, shot, open, enter, btns, sld };
};
