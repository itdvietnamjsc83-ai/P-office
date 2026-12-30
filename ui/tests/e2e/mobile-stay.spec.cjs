/* 28/12/2026 (W140 trên di động) – Bấm lệnh trên bảng lệnh của điện thoại, thanh lệnh màn trong thì trang đứng yên, kể cả khi bàn phím ảo làm khung
   nhìn thấp lại; con trỏ ở trang khác cũng không kéo trang nhảy đi. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ';
  const cx = await page.context().browser().newContext({ hasTouch: true, isMobile: true, viewport: { width: 384, height: 832 } }); const p = await cx.newPage(); p.setDefaultTimeout(15000);
  await p.addInitScript(() => { window.__poMobile = true; });
  for (const [ff, w, h] of [['phone', 384, 832], ['tablet', 816, 906]]) {
    await p.setViewportSize({ width: w, height: h }); await p.goto('about:blank'); await p.goto(baseURL + '?ff=' + ff + '#writer'); await p.waitForSelector(H + '.body-ed');
    await p.evaluate((H) => { const ed = document.querySelector(H + '.body-ed'); ed.innerHTML = Array.from({ length: 130 }, (_, i) => (i % 12 ? `<p>Đoạn ${i}# ${'Nội dung dài để tài liệu có nhiều trang. '.repeat(6)}</p>` : `<h1>Mục ${i}#</h1>`)).join(''); ed.dispatchEvent(new Event('input', { bubbles: true })); }, H);
    await p.waitForTimeout(1500);
    const see = (n) => p.evaluate(([H, n]) => { [...document.querySelectorAll(H + '.body-ed > *')].find((x) => x.textContent.includes(` ${n}#`)).scrollIntoView({ block: 'center' }); }, [H, n]);
    const at = (n) => p.evaluate(([H, n]) => { const x = [...document.querySelectorAll(H + '.body-ed > *, ' + H + '.body-ed li')].filter((x) => x.textContent.includes(` ${n}#`)).pop(), v = document.querySelector(H + '.writer-scroll').getBoundingClientRect(); return Math.round(x.getBoundingClientRect().top - v.top); }, [H, n]);
    const tapIn = async (n) => { const b = await p.evaluate(([H, n]) => { const r = [...document.querySelectorAll(H + '.body-ed > *')].find((x) => x.textContent.includes(` ${n}#`)).getBoundingClientRect(); return [r.left + r.width / 2, r.top + 6]; }, [H, n]); await p.touchscreen.tap(...b); await p.waitForTimeout(300); };
    const run = async (t) => {
      if (ff === 'phone') { await p.locator(H + '.m-bar button:has-text("Trang đầu")').first().tap(); await p.waitForTimeout(300); }
      else { await p.locator('nav.tabs button.tab:text-is("Trang đầu")').tap(); await p.waitForTimeout(200); }
      let b = p.locator(`${ff === 'phone' ? '.m-sheet ' : ''}button[title^="${t}"]:visible`).first();
      if (!(await b.count())) { await p.locator('.t-more-btn:visible').first().tap(); await p.waitForTimeout(300); b = p.locator(`.m-sheet button[title^="${t}"]`).first(); }
      await b.scrollIntoViewIfNeeded(); await b.tap(); await p.waitForTimeout(700);
      if (await p.locator('.m-sheet').count()) { await p.keyboard.press('Escape'); await p.waitForTimeout(300); }
    };
    for (const kb of [0, 330]) {
      const what = `${ff}${kb ? ', bàn phím ảo đang mở' : ''}`; step(what);
      await p.setViewportSize({ width: w, height: h - kb }); await p.waitForTimeout(400);
      for (const t of ['Đậm', 'Căn giữa', 'Danh sách đánh số']) {
        await see(65); await tapIn(65); let y0 = await at(65); await run(t); let y1 = await at(65);
        expect.ok(Math.abs(y1 - y0) < 40, `${what} › ${t}: con trỏ ở đoạn 65, trang dời ${y1 - y0}`);
        await see(2); await tapIn(2); await see(65); await p.waitForTimeout(200); y0 = await at(65); await run(t); y1 = await at(65);
        expect.ok(Math.abs(y1 - y0) < 40, `${what} › ${t}: con trỏ ở trang đầu, trang dời ${y1 - y0}`);
      }
    }
  }
  await cx.close();
};
