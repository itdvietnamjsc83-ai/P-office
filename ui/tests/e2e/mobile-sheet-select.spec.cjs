/* 26/12/2026 – Sheet trên màn cảm ứng: bôi đen nhiều ô bằng ngón tay như Excel di động. Chạm một ô → hai chấm tròn ở góc trên trái và
   dưới phải; kéo chấm để nới/thu vùng, kéo tới mép thì tự cuộn; chạm nhẹ lên chấm = chạm ô bên dưới; cả cột/hàng: chấm ở tiêu đề;
   gõ công thức: chấm nới vùng tham chiếu. Kéo ngón tay ngoài chấm vẫn là cuộn trang. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  for (const [vp, ff] of [[{ width: 412, height: 892 }, 'phone'], [{ width: 712, height: 829 }, 'tablet']]) {
    const who = ff === 'phone' ? 'Điện thoại' : 'Màn trong';
    const ctx = await browser.newContext({ viewport: vp, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
    const page = await ctx.newPage(); const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
    await page.goto(baseURL + '?ff=' + ff + '#sheet');
    const H = '.doc-host:not([hidden])';
    await page.waitForSelector(`${H} td[data-a="A4"]`); await page.waitForTimeout(500);
    const cdp = await ctx.newCDPSession(page);
    const T = (type, pts) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: pts });
    const cell = async (a) => { const b = await page.locator(`${H} td[data-a="${a}"]`).boundingBox(); return { x: b.x + b.width / 2, y: b.y + b.height / 2, r: b.x + b.width, b: b.y + b.height, l: b.x, t: b.y }; };
    const tap = async (a) => { const c = await cell(a); await page.touchscreen.tap(c.x, c.y); await page.waitForTimeout(400); };
    const dot = async (k) => { const b = await page.locator(`${H} .tsel-h.${k} i`).boundingBox(); return b && { x: b.x + b.width / 2, y: b.y + b.height / 2 }; };
    const drag = async (a, z, hold = 0, n = 10) => {
      await T('touchStart', [a]);
      for (let i = 1; i <= n; i++) { await T('touchMove', [{ x: a.x + ((z.x - a.x) * i) / n, y: a.y + ((z.y - a.y) * i) / n }]); await page.waitForTimeout(16); }
      if (hold) await page.waitForTimeout(hold);
      await T('touchEnd', []); await page.waitForTimeout(400); // Chrome bỏ qua cú chạm tới sát ngay sau một lần kéo (<200 ms)
    };
    const sel = () => page.evaluate((h) => { const x = [...document.querySelectorAll(h + ' td.sel')].map((e) => e.dataset.a); return x.length ? x[0] + ':' + x[x.length - 1] + ' ' + x.length : ''; }, H);
    const near = (p, x, y) => p && Math.abs(p.x - x) <= 2 && Math.abs(p.y - y) <= 2;

    step(who + ': chạm A4 → hai chấm đúng góc ô; kéo chấm dưới phải tới B8 → chọn A4:B8');
    await tap('A4');
    let c = await cell('A4');
    expect.ok(near(await dot('s'), c.l, c.t) && near(await dot('e'), c.r, c.b), who + ': chấm ở góc A4 ' + JSON.stringify([await dot('s'), await dot('e'), c]));
    await drag(await dot('e'), await cell('B8'));
    expect.equal(await sel(), 'A4:B8 10', who);
    c = await cell('B8'); expect.ok(near(await dot('e'), c.r, c.b), who + ': chấm theo tới góc B8');

    step(who + ': kéo chấm trên trái lên A2 → A2:B8; kéo chấm dưới phải vượt qua góc đối diện → vùng lật');
    await drag(await dot('s'), await cell('A2')); expect.equal(await sel(), 'A2:B8 14', who);
    await tap('B6'); await drag(await dot('e'), await cell('A3')); expect.equal(await sel(), 'A3:B6 8', who);

    step(who + ': chạm giữ trong vùng → menu, vùng giữ nguyên; kéo ngón tay ngoài chấm → không đổi vùng');
    const m = await cell('A4'); await T('touchStart', [m]); await page.waitForTimeout(1700); await T('touchEnd', []); await page.waitForTimeout(250);
    expect.equal(await sel(), 'A3:B6 8', who + ': menu giữ vùng'); await page.keyboard.press('Escape'); await page.waitForTimeout(150);
    await drag(await cell('B14'), await cell('B9')); expect.equal(await sel(), 'A3:B6 8', who + ': kéo cuộn không đổi vùng');

    step(who + ': kéo chấm tới mép dưới rồi giữ → lưới tự cuộn, vùng nới ra ngoài màn hình; cuộn về đầu thì vùng còn nguyên');
    await page.evaluate((h) => document.querySelector(h + ' .sheet-scroll').scrollTo(0, 0), H); await page.waitForTimeout(300);
    await tap('A2'); const sc = await page.locator(`${H} .sheet-scroll`).boundingBox(); const d0 = await dot('e');
    await drag(d0, { x: d0.x, y: sc.y + sc.height - 4 }, 1200);
    const far = await page.evaluate((h) => { const s = document.querySelector(h + ' .sheet-scroll'); const x = [...s.querySelectorAll('td.sel')].pop()?.dataset.a; return { top: s.scrollTop, end: x, s: getComputedStyle(s.querySelector('.tsel-h.s')).display, e: getComputedStyle(s.querySelector('.tsel-h.e')).display }; }, H);
    expect.ok(far.top > 200 && Number(far.end.slice(1)) > 35, who + ': tự cuộn ' + JSON.stringify(far));
    expect.deepEqual([far.s, far.e], ['none', 'block'], who + ': chấm ngoài màn hình thì ẩn');
    await page.evaluate((h) => document.querySelector(h + ' .sheet-scroll').scrollTo(0, 0), H); await page.waitForTimeout(400);
    expect.ok((await sel()).startsWith('A2:'), who); expect.ok(near(await dot('s'), (await cell('A2')).l, (await cell('A2')).t), who + ': chấm đầu hiện lại');

    step(who + ': chạm tiêu đề cột B → hai chấm trên tiêu đề; kéo sang C → chọn cột B:C');
    const th = (k) => page.locator(`${H} thead th`).nth(k).boundingBox();
    const hb = await th(2); await page.touchscreen.tap(hb.x + hb.width / 2, hb.y + hb.height / 2); await page.waitForTimeout(400);
    const hc = await th(3); await drag(await dot('e'), { x: hc.x + hc.width / 2, y: hc.y + hc.height / 2 });
    expect.equal(await page.locator(`${H} thead th.hl`).allInnerTexts().then((x) => x.join('')), 'BC', who);

    step(who + ': chạm hàng 5 → kéo chấm xuống hàng 7 → chọn hàng 5–7');
    const rh = (r) => page.locator(`${H} tr[data-r="${r}"] > th`).boundingBox();
    const h5 = await rh(4); await page.touchscreen.tap(h5.x + h5.width / 2, h5.y + h5.height / 2); await page.waitForTimeout(400);
    const h7 = await rh(6); await drag(await dot('e'), { x: h7.x + h7.width / 2, y: h7.y + h7.height / 2 });
    expect.equal(await page.locator(`${H} tbody th.hl`).allInnerTexts().then((x) => x.join()), '5,6,7', who);

    step(who + ': chạm hai lần ở góc ô (trên chấm) vẫn vào sửa ô; gõ =SUM( rồi kéo chấm → C2:C6');
    await tap('C16'); await tap('A16'); c = await cell('A16');
    const pd = await dot('e'); await page.touchscreen.tap(pd.x - 3, pd.y - 3); await page.waitForTimeout(80); await page.touchscreen.tap(pd.x - 3, pd.y - 3); await page.waitForTimeout(300);
    expect.equal(await page.locator(`${H} .cell-input`).count() > 0, true, who + ': vào sửa ô');
    await page.keyboard.press('Escape'); await tap('C16'); c = await cell('A16'); // lần đầu trúng ô, lần sau trúng chấm vừa hiện
    await page.touchscreen.tap(c.r - 4, c.b - 4); await page.waitForTimeout(120); await page.touchscreen.tap(c.r - 4, c.b - 4); await page.waitForTimeout(300);
    expect.equal(await page.locator(`${H} .cell-input`).count() > 0, true, who + ': chạm hai lần, chấm hiện giữa chừng');
    await page.keyboard.type('=SUM('); await tap('C2');
    await drag(await dot('e'), await cell('C6'));
    expect.equal(await page.locator(`${H} textarea.cell-input`).inputValue(), '=SUM(C2:C6', who);
    await page.keyboard.type(')'); await page.keyboard.press('Enter'); await page.waitForTimeout(200);
    expect.equal(await page.locator(`${H} td[data-a="A16"]`).innerText(), '15', who);
    expect.deepEqual(errs, []);
    await ctx.close();
  }
  step('Máy tính: không có chấm tròn, vẫn có ô vuông điền');
  const p = await browser.newPage(); await p.goto(baseURL + '#sheet'); await p.waitForSelector('td[data-a="A4"]');
  expect.equal(await p.locator('.tsel-h').count(), 0); expect.ok(await p.locator('.fill-handle').isVisible());
  await p.close();
};
