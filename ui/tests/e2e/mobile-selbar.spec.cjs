/* 31/12/2026 – Dòng lệnh nhỏ trên chữ vừa chọn (Chép, Chọn tất cả, Thêm) và kính lúp khi kéo con trỏ, kéo hai đầu vùng chọn. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const b = page.context().browser(), errs = [];
  const run = async (w, h, ff, q = '') => {
    const cx = await b.newContext({ hasTouch: true, isMobile: true, viewport: { width: w, height: h }, permissions: ['clipboard-read', 'clipboard-write'] }), p = await cx.newPage(); p.setDefaultTimeout(12000); p.on('pageerror', (e) => errs.push(e.message));
    await p.addInitScript(() => { window.__poMobile = true; window.__g = []; window.PoAndroid = { keyboard() {}, takeIntentUri: () => null, immersive() {}, magnify: (...a) => window.__g.push(a), magnifyEnd: () => window.__g.push('tat') }; });
    const cdp = await cx.newCDPSession(p), T = (type, x, y) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: type === 'touchEnd' ? [] : [{ x, y }] });
    const tap = async (x, y, n = 1) => { for (let i = 0; i < n; i++) { await T('touchStart', x, y); await p.waitForTimeout(40); await T('touchEnd'); await p.waitForTimeout(80); } await p.waitForTimeout(450); };
    const drag = async (x, y, x1, y1) => { await T('touchStart', x, y); for (let i = 1; i <= 8; i++) { await T('touchMove', x + ((x1 - x) * i) / 8, y + ((y1 - y) * i) / 8); await p.waitForTimeout(20); } };
    const at = async (t, block = 'center') => { await p.evaluate(([t, block]) => [...document.querySelectorAll('.body-ed p')].find((e) => e.textContent.includes(t)).scrollIntoView({ block }), [t, block]); await p.waitForTimeout(200); return p.evaluate((t) => { for (const e of document.querySelectorAll('.body-ed p')) { const k = document.createTreeWalker(e, 4); let n; while ((n = k.nextNode())) { const i = n.data.indexOf(t); if (i < 0) continue; const g = document.createRange(); g.setStart(n, i); g.setEnd(n, i + t.length); const r = g.getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; } } }, t); };
    const st = () => p.evaluate(() => { const e = document.querySelector('.sel-bar'), s = getSelection(), r = e.getBoundingClientRect(), q = s.rangeCount && !s.isCollapsed ? s.getRangeAt(0).getClientRects()[0] : null; return { on: e.style.display !== 'none', t: s.toString(), l: r.left, r: r.right, top: r.top, bot: r.bottom, y: q?.top, yb: q?.bottom, k: [...e.children].map((c) => c.textContent) }; });
    await p.goto(baseURL + '?ff=' + ff + q + '#writer'); await p.waitForSelector('.body-ed'); await p.waitForTimeout(900);

    step(`${ff} ${w}×${h}: chạm một lần không hiện gì, chạm đúp hiện một dòng ngay trên chữ`);
    let c = await at('chức'); await tap(...c); expect.equal((await st()).on, false); await p.waitForTimeout(300);
    await tap(...c, 2); let s = await st(); expect.equal(s.t.trim(), 'chức'); expect.ok(s.on); expect.deepEqual(s.k, ['Chép', 'Chọn tất cả', 'Thêm']);
    expect.ok(s.l >= 0 && s.r <= w, 'không tràn màn hình'); expect.ok(s.bot <= s.y && s.y - s.bot < 16, `sát trên chữ: ${s.bot} – ${s.y}`);

    step('Thêm mở bảng lệnh đầy đủ, vẫn giữ chữ đang chọn'); await tap((await p.locator('.sel-bar [data-k=more]').boundingBox()).x + 20, s.top + 20); await p.waitForTimeout(200);
    expect.ok(await p.evaluate(() => document.body.innerText.includes('Sao chép'))); expect.equal((await st()).t.trim(), 'chức'); expect.equal((await st()).on, false, 'không che bảng lệnh');
    await p.keyboard.press('Escape'); await p.waitForTimeout(300);

    step('Chép'); c = await at('chức'); await p.waitForTimeout(300); await tap(c[0], c[1] + 60); await p.waitForTimeout(400); await tap(...c, 2); s = await st(); expect.ok(s.on);
    await p.locator('.sel-bar [data-k=copy]').tap(); await p.waitForTimeout(300); expect.equal((await p.evaluate(() => navigator.clipboard.readText())).trim(), 'chức'); expect.equal((await st()).on, true, 'chữ còn bôi đen thì dòng lệnh còn hiện');

    step('dòng lệnh gọn, đầu bo tròn, cuộn trang thì chạy theo chữ, bỏ chọn thì mất'); s = await st(); expect.ok(s.bot - s.top <= 34 && s.r - s.l < 230, `cỡ ${s.r - s.l} × ${s.bot - s.top}`); expect.ok(await p.evaluate(() => parseFloat(getComputedStyle(document.querySelector('.sel-bar')).borderRadius) >= 15));
    await p.evaluate(() => { document.querySelector('.writer-scroll').scrollTop += 60; }); await p.waitForTimeout(350); let s1 = await st(); expect.ok(s1.on && Math.abs((s1.y - s1.bot) - (s.y - s.bot)) < 1.5, 'đi theo chữ khi cuộn'); if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}/selbar-${ff}.png` });
    await p.waitForTimeout(1500); expect.ok((await st()).on, 'để yên vẫn hiện'); c = await at('chức'); await p.waitForTimeout(300); await tap(c[0], c[1] + 60); expect.equal((await st()).on, false);

    step('kéo đầu cuối vùng chọn: có kính lúp, nhả tay thì tắt và dòng lệnh hiện lại'); await p.waitForTimeout(400); await tap(c[0], c[1] + 60); await p.waitForTimeout(400); await tap(...c, 2);
    const hs = await p.evaluate(() => [...document.querySelectorAll('.sel-h')].map((e) => { const r = e.getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; })); expect.equal(hs.length, 2);
    for (const [i, dx] of [[1, 60], [0, -40]]) {
      const h0 = await p.evaluate((i) => { const r = document.querySelectorAll('.sel-h')[i].getBoundingClientRect(); return [r.left, r.top + 12]; }, i);
      const t0 = (await st()).t; await p.evaluate(() => { window.__g = []; }); await drag(...h0, h0[0] + dx, h0[1]);
      let g = await p.evaluate(() => window.__g); expect.ok(g.length > 0 && g.every((x) => x !== 'tat'), 'kính lúp chạy theo tay cầm ' + i); const m = g.at(-1); expect.ok(m[0] > 0 && m[0] < 1 && m[1] > 0 && m[1] < 1 && m[2] >= 1.5 && m[2] <= 3);
      expect.equal((await st()).on, false, 'đang kéo thì ẩn dòng lệnh'); await T('touchEnd'); await p.waitForTimeout(450);
      expect.equal((await p.evaluate(() => window.__g.at(-1))), 'tat'); const t1 = (await st()).t; expect.ok(t1.length > t0.length && t1.includes(t0.trim()), `vùng chọn dài thêm: ${t0} → ${t1}`); expect.ok((await st()).on);
    }

    step('kéo con trỏ: con trỏ chạy theo, có kính lúp, trang không cuộn'); await p.waitForTimeout(400); c = await at('chức'); await tap(c[0], c[1] + 60); await p.waitForTimeout(500); await tap(c[0], c[1]); await p.waitForTimeout(300);
    const cr = () => p.evaluate(() => { const r = getSelection().getRangeAt(0).getClientRects()[0]; return [r.left, r.top, r.height, getSelection().isCollapsed, document.querySelector('.writer-scroll').scrollTop]; });
    const c0 = await cr(); await p.evaluate(() => { window.__g = []; }); await drag(c0[0], c0[1] + c0[2] / 2, c0[0] + 70, c0[1] + c0[2] / 2);
    const c1 = await cr(); expect.ok(Math.abs(c1[0] - c0[0] - 70) < 14, `con trỏ theo ngón tay: ${c0[0]} → ${c1[0]}`); expect.ok(c1[3]); expect.equal(c1[4], c0[4]); expect.ok((await p.evaluate(() => window.__g.length)) > 1); await T('touchEnd'); await p.waitForTimeout(200); expect.equal((await p.evaluate(() => window.__g.at(-1))), 'tat'); expect.ok(Math.abs((await cr())[0] - c1[0]) < 1, 'nhả tay con trỏ ở nguyên');

    step('vuốt chỗ khác vẫn cuộn trang, không kéo con trỏ'); await p.evaluate(() => { window.__g = []; }); await drag(c1[0], c1[1] + 160, c1[0], c1[1] + 40); await T('touchEnd'); await p.waitForTimeout(500); expect.ok((await cr())[4] > c1[4]); expect.equal(await p.evaluate(() => window.__g.length), 0);

    step('Chọn tất cả: chọn cả thân bài, dòng lệnh còn trong màn hình'); await p.waitForTimeout(400); c = await at('chức'); await tap(...c, 2); await p.locator('.sel-bar [data-k=all]').tap(); await p.waitForTimeout(700); s = await st(); expect.ok(s.t.length > 1500); expect.ok(s.on && s.top >= 0 && s.bot <= h);
    await cx.close();
  };
  await run(384, 832, 'phone'); await run(816, 906, 'tablet');
  expect.deepEqual(errs, []);
};
