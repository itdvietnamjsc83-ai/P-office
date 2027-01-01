/* 27/12/2026 (màn trong, tệp có trang dọc lẫn trang ngang): phóng to tới khi khung tài liệu rộng hơn màn hình thì thước lệch khỏi trang.
   Thước phải thẳng mép với trang chứa con trỏ ở mọi mức thu phóng, cả khi cuộn ngang; chưa đặt con trỏ thì theo trang đầu. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const H = '.doc-host:not([hidden]) ';
module.exports = async ({ browser, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'ruler-align.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_pct_orient.py'), f]);
  for (const [name, w, h, q] of [['máy tính', 1366, 900, ''], ['cửa sổ hẹp', 900, 700, ''], ['màn trong', 712, 829, '?ff=tablet'], ['điện thoại', 412, 892, '?ff=phone']]) {
    const ctx = await browser.newContext({ viewport: { width: w, height: h }, hasTouch: !!q }), p = await ctx.newPage();
    await p.goto(baseURL + q);
    const [ch] = await Promise.all([p.waitForEvent('filechooser'), p.click('button.launch.open')]); await ch.setFiles(f);
    await p.waitForSelector(H + '.body-ed'); await p.waitForTimeout(1500);
    if (!(await p.locator(H + '.ruler').count())) { // máy cảm ứng: thước tắt sẵn, bật ở thẻ Xem
      await p.locator('button:visible:text-is("Xem")').first().click(); await p.waitForTimeout(300);
      if (name === 'màn trong') await p.locator('.t-more-btn:visible').click();
      await p.locator('button:visible:has-text("Thước")').first().click(); await p.waitForSelector(H + '.ruler');
    }
    const check = async (what, land) => {
      for (const left of [0, 9999]) {
        const r = await p.evaluate(([H, left, land]) => {
          document.querySelector(H + '.writer-scroll').scrollLeft = left;
          const s = [...document.querySelectorAll(H + '.body-sec > .sheet')].map((e) => e.getBoundingClientRect()).find((e) => (e.width > e.height) === land), i = document.querySelector(H + '.ruler-in').getBoundingClientRect();
          return [i.left - s.left, i.right - s.right].map((v) => Math.round(v * 10) / 10);
        }, [H, left, land]);
        expect.equal(await p.evaluate((H) => { const i = document.querySelector(H + '.ruler-in').getBoundingClientRect(); return [...document.querySelectorAll(H + '.ruler-in > span')].filter((e) => { const b = e.getBoundingClientRect(); return b.left < i.left - 1 || b.right > i.right + 1; }).length; }, H), 0, name + ': số đo chìa ra ngoài thước');
        expect.ok(r.every((v) => Math.abs(v) <= 1), `${name}, ${what}, cuộn ngang ${left}: thước lệch ${r} px`);
      }
    };
    step(name + ': chưa đặt con trỏ, thước theo trang đầu'); await check('mới mở', false);
    for (const land of [false, true]) {
      step(`${name}: con trỏ ở trang ${land ? 'ngang' : 'dọc'}, phóng dần tới trên 150%`);
      await p.evaluate(([H, land]) => {
        const sh = [...document.querySelectorAll(H + '.body-sec > .sheet')].map((e) => e.getBoundingClientRect()).find((e) => (e.width > e.height) === land), ed = document.querySelector(H + '.body-ed');
        const e = [...ed.querySelectorAll('p')].find((x) => { const b = x.getBoundingClientRect(); return b.height && b.top > sh.top && b.bottom < sh.bottom; });
        ed.focus(); const r = document.createRange(); r.setStart(e, 0); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
      }, [H, land]);
      await p.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' }))); await p.waitForTimeout(250);
      for (const [d, z] of [[-40, 60], [20, 80], [20, 100], [30, 130], [30, 160]]) {
        await p.evaluate((d) => window.dispatchEvent(new CustomEvent('po-zoom', { detail: d })), d); await p.waitForTimeout(300); await check(z + '%', land);
      }
    }
    await ctx.close();
  }
};
