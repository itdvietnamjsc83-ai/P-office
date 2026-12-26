/* 26/12/2026 – Samsung DeX dùng điện thoại làm bàn di chuột: thao tác kéo tới trang dưới dạng CHẠM. Sheet: kéo từ một ô chọn nhiều ô, giữ vài giây rồi
   kéo cũng vậy; kéo ô vuông điền; giữ không kéo mở menu. Ngón tay trên màn hình cảm ứng: vuốt vẫn cuộn, giữ rồi kéo mới chọn. Writer: kéo bôi đen chữ. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  if (browser.browserType().name() !== 'chromium') { step('Chỉ có trên Android'); return; }
  const ctx = await browser.newContext({ viewport: { width: 1600, height: 900 }, hasTouch: true, isMobile: true });
  await ctx.addInitScript(() => { window.__poMobile = true; window.__pad = true; window.PoAndroid = { print() {}, takeIntentUri: () => null, isDesktopMode: () => true, density: () => 1, fromPad: () => window.__pad }; });
  const p = await ctx.newPage(); const errs = []; p.on('pageerror', (e) => errs.push(String(e)));
  const cdp = await ctx.newCDPSession(p), T = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts });
  const drag = async (a, b, hold = 0) => {
    await T('touchStart', [a]); if (hold) await p.waitForTimeout(hold);
    for (let i = 1; i <= 8; i++) { await T('touchMove', [{ x: a.x + (b.x - a.x) * i / 8, y: a.y + (b.y - a.y) * i / 8 }]); await p.waitForTimeout(25); }
    await T('touchEnd', []); await p.waitForTimeout(300);
  };
  const mid = async (sel) => { const r = await p.locator(sel).first().boundingBox(); return { x: r.x + r.width / 2, y: r.y + r.height / 2 }; };
  const cell = (a) => mid(`td[data-a="${a}"]`);
  const ref = () => p.locator('.namebox input, input.namebox').first().inputValue();
  const cells = () => p.evaluate(() => [...document.querySelectorAll('.grid td.sel, .grid td.insel, .grid td.in-sel')].map((e) => e.dataset.a).join());
  await p.goto(baseURL + '#sheet'); await p.waitForSelector('td[data-a="C17"]'); await p.waitForTimeout(500);
  expect.equal(await p.evaluate(() => document.documentElement.dataset.ff), 'desktop');
  const picked = async () => p.evaluate(() => document.querySelector('.statusbar')?.innerText ?? '');
  for (const [n, hold] of [['kéo ngay', 0], ['giữ 1,2 giây rồi kéo', 1200]]) {
    step('Sheet, bàn di chuột: ' + n);
    await p.locator('td[data-a="A1"]').click(); await drag(await cell('B16'), await cell('D19'), hold);
    expect.equal(await p.locator('.pop-menu').count(), 0, 'không mở menu khi kéo');
    await p.keyboard.type('7'); await p.keyboard.press('Control+Enter'); await p.waitForTimeout(200);
    expect.equal(await p.evaluate(() => ['B16', 'D16', 'C18', 'B19', 'D19'].map((a) => document.querySelector(`td[data-a="${a}"]`).innerText.trim()).join()), '7,7,7,7,7', 'vùng B16:D19 được chọn');
    await p.keyboard.press('Control+z'); await p.waitForTimeout(200);
  }
  step('Sheet: giữ không kéo → menu của ô');
  const c = await cell('C17'); await T('touchStart', [c]); await p.waitForTimeout(900); await T('touchEnd', []); await p.waitForTimeout(300);
  expect.equal(await p.locator('.pop-menu').count(), 1); await p.keyboard.press('Escape');
  step('Sheet, ngón tay trên màn hình: vuốt là cuộn, giữ rồi kéo là chọn');
  await p.evaluate(() => { window.__pad = false; });
  await p.locator('td[data-a="A1"]').click(); await drag(await cell('B16'), await cell('D19'), 600);
  await p.keyboard.type('8'); await p.keyboard.press('Control+Enter'); await p.waitForTimeout(200);
  expect.equal((await p.locator('td[data-a="D19"]').innerText()).trim(), '8'); await p.keyboard.press('Control+z');
  await p.locator('td[data-a="A1"]').click(); await drag(await cell('B18'), await cell('B6')); await p.waitForTimeout(400);
  expect.ok(await p.evaluate(() => { let e = document.querySelector('.grid'); while (e && !e.scrollTop) e = e.parentElement; return !!e; }), 'vuốt cuộn trang tính');
  step('Writer, bàn di chuột: kéo bôi đen chữ');
  await p.goto('about:blank'); await p.goto(baseURL + '#writer'); await p.waitForSelector('.body-ed p'); await p.waitForTimeout(700);
  const q = await p.evaluate(() => { const l = [...document.querySelectorAll('.body-ed > p')].filter((x) => x.textContent.length > 120)[0]; l.scrollIntoView({ block: 'center' }); const r = l.getBoundingClientRect(); return { x: r.x + 20, y: r.y + 10, w: r.width }; });
  await drag({ x: q.x, y: q.y }, { x: q.x + q.w / 2, y: q.y });
  expect.ok((await p.evaluate(() => getSelection().toString())).length > 15, 'bôi đen được chữ: ' + await p.evaluate(() => getSelection().toString()));
  expect.equal(errs.join(), ''); await ctx.close();
};
