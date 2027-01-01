/* 31/12/2026: phần hình khối, SmartArt, trường ngày của bản máy tính, làm bằng ngón tay ở màn ngoài và màn trong:
   chạm hình trong bảng là đặt ngay (không phải kéo như chuột), Nét vẽ tay thì kéo ngón để vẽ, hộp SmartArt nằm trọn màn hình; chạm đúp vào ngày chọn cả ngày, chạm ba chọn cả đoạn. */
const { kit } = require('./lib/focus.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  const { cx, p, errs, H, T } = await kit({ page, baseURL }); p.setDefaultTimeout(8000);
  const SEL = { writer: '.body-ed .wsh', sheet: '.sh-shape, .shp', slide: '' };
  for (const [who, w, h] of [['Màn ngoài', 384, 832], ['Màn trong', 712, 829]]) for (const app of ['writer', 'sheet', 'slide']) {
    const open = async () => { await p.setViewportSize({ width: w, height: h }); await p.goto('about:blank'); await p.goto(baseURL + '?ff=' + (w < 600 ? 'phone' : 'tablet')); await p.locator('.launch-' + app + ':visible').first().tap(); await p.waitForTimeout(1000); };
    const count = () => p.evaluate(([H, s, app]) => (app === 'slide' ? document.querySelector(H + '.slide-stage .slide').querySelectorAll('svg').length : document.querySelectorAll(s.split(',').map((x) => H + x.trim()).join(',')).length), [H, SEL[app], app]);
    const ins = async (label) => { await p.locator(w < 600 ? '.m-tabs button:visible' : '.t-tabs button:visible', { hasText: /^Chèn$/ }).first().tap(); await p.waitForTimeout(350); const l = p.locator('.m-sheet button:visible, .t-bar button:visible, .t-dock button:visible', { hasText: label }).first(); await l.scrollIntoViewIfNeeded(); await l.tap(); await p.waitForTimeout(400); };
    const pick = async (n) => { const l = p.locator(`.pop-menu [title*="${n}"], .pop-menu [aria-label*="${n}"]`).first(); await l.scrollIntoViewIfNeeded(); await l.tap(); await p.waitForTimeout(500); };
    const ctr = async () => { const b = await p.locator(H + (app === 'writer' ? '.body-sec > .sheet' : app === 'sheet' ? '.sheet-scroll' : '.slide-stage .slide')).first().boundingBox(); return [b.x + b.width / 2, b.y + Math.min(b.height, 500) / 2]; };
    await step(`${who}, ${app}: chạm hình là đặt ngay; vẽ tay bằng ngón; SmartArt`, async () => {
      await open(); let n = await count(); await ins('Hình khối'); await pick('Hình chữ nhật'); let m = await count(); expect.ok(m > n, `không có hình (${n} → ${m})`);
      await ins('Hình khối'); await pick('Nét vẽ tay'); n = await count(); const [x, y] = await ctr(); await T('touchStart', [[x - 40, y]]); for (let i = 1; i <= 12; i++) { await T('touchMove', [[x - 40 + i * 6, y + Math.sin(i) * 14]]); await p.waitForTimeout(16); } await T('touchEnd', []); await p.waitForTimeout(500);
      m = await count(); expect.ok(m > n, `nét vẽ tay không vào (${n} → ${m})`);
      await ins('SmartArt'); await p.waitForSelector('.sma'); await p.waitForTimeout(300);
      const d = await p.evaluate(() => { const r = document.querySelector('.dlg').getBoundingClientRect(), b = document.querySelector('.dlg-body'); return [r.left, r.top, innerWidth - r.right, innerHeight - r.bottom, 1 - (b.scrollWidth - b.clientWidth)]; }); expect.ok(d.every((v) => v >= 0), 'hộp SmartArt tràn màn hình ' + d);
      n = await count(); await p.locator('.dlg button', { hasText: 'Đồng ý' }).tap(); await p.waitForTimeout(700); m = await count(); expect.ok(m > n, `không có SmartArt (${n} → ${m})`);
    });
    if (app === 'writer') await step(`${who}: chạm đúp, chạm ba vào trường ngày`, async () => {
      await open(); await p.evaluate((H) => { document.querySelector(H + '.body-ed p').innerHTML = 'Hà Nội, <span class="fld" data-f="date" contenteditable="false">31/12/2026</span> và chữ sau'; }, H); await p.waitForTimeout(400);
      const f = await p.locator(H + '.body-ed .fld').first().boundingBox(), sel = () => p.evaluate(() => getSelection().toString().trim());
      const tap = async (k) => { for (let i = 0; i < k; i++) { await T('touchStart', [[f.x + f.width / 2, f.y + f.height / 2]]); await p.waitForTimeout(40); await T('touchEnd', []); await p.waitForTimeout(90); } await p.waitForTimeout(500); };
      await tap(2); expect.equal(await sel(), '31/12/2026'); await p.waitForTimeout(700); await tap(3); expect.equal(await sel(), 'Hà Nội, 31/12/2026 và chữ sau');
    });
  }
  expect.deepEqual(errs, []); await cx.close();
};
