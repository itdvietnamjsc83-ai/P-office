/* S34 – Ctrl + con lăn chỉ thu phóng tài liệu (bảng tính, trang Writer, trang chiếu) như Office, không phóng cả giao diện.
   Giả lập đoạn mã thu phóng cả cửa sổ của vỏ Tauri cũ (nghe 'mousewheel' + ctrlKey ở window): nó không được nhận sự kiện. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.addInitScript(() => {
    window.__shellZoom = 0;
    window.addEventListener('mousewheel', (e) => { if (e.ctrlKey) window.__shellZoom++; });
  });
  const pct = async () => parseInt(await page.locator('.st-pct:visible').last().innerText(), 10);
  const wheelAt = async (sel, dy) => {
    const b = await page.locator(sel).first().boundingBox();
    await page.mouse.move(Math.max(0, b.x) + Math.min(b.width / 2, 500), Math.max(0, b.y) + Math.min(20, b.height / 2));
    await page.keyboard.down('Control'); await page.mouse.wheel(0, dy); await page.keyboard.up('Control');
    await page.waitForTimeout(150);
  };
  for (const [app, area] of [['sheet', '.cells'], ['writer', '.workspace'], ['slide', '.workspace']]) {
    step(`${app}: Ctrl + con lăn trên tài liệu và trên Ribbon chỉ đổi % thu phóng của tài liệu`);
    await page.goto('about:blank'); await page.goto(baseURL + '#' + app); await page.waitForSelector(app === 'sheet' ? '.cells' : app === 'writer' ? '.body-ed' : '.workspace'); await page.waitForSelector('.st-pct');
    // mức đầu có thể lẻ (Writer mở vừa bề rộng, vd 72%): nấc đầu làm tròn về bội số 10 như thanh trượt
    await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' }))); await page.waitForTimeout(150);
    const z0 = await pct();
    const ribbonH0 = await page.locator('.ribbon:visible').first().evaluate((e) => e.getBoundingClientRect().height).catch(() => 0);
    await wheelAt(area, -100);
    expect.equal(await pct(), z0 + 10, 'phóng to 10% trên vùng tài liệu');
    await wheelAt(area, 100); await wheelAt(area, 100);
    expect.equal(await pct(), z0 - 10, 'thu nhỏ 10%');
    await wheelAt('.ribbon:visible', -100);
    expect.equal(await pct(), z0, 'con lăn trên Ribbon cũng chỉ thu phóng tài liệu');
    const ribbonH1 = await page.locator('.ribbon:visible').first().evaluate((e) => e.getBoundingClientRect().height).catch(() => 0);
    expect.equal(ribbonH1, ribbonH0, 'Ribbon giữ nguyên cỡ');
    expect.equal(await page.evaluate(() => window.__shellZoom), 0, 'bộ thu phóng cả cửa sổ không nhận được Ctrl + con lăn');
    expect.equal(await page.evaluate(() => window.visualViewport ? window.visualViewport.scale : 1), 1, 'trang không bị phóng');
  }
  step('W32: Writer thu phóng chỉ phóng to như ảnh – vị trí từng đoạn (ngắt dòng, ngắt trang) giữ nguyên ở mọi mức');
  await page.goto('about:blank'); await page.goto(baseURL + '#writer'); await page.waitForSelector('.body-ed'); await page.waitForTimeout(800);
  const lay = () => page.evaluate(() => [...document.querySelector('.body-sec .body-ed').children].map((e) => e.offsetTop + ':' + e.offsetHeight).join(','));
  const base = await lay();
  for (const d of [-10, -10, -30, 80, 50]) {
    await page.evaluate((d) => window.dispatchEvent(new CustomEvent('po-zoom', { detail: d })), d); await page.waitForTimeout(300);
    // lưới nhiều trang (cột CSS) đổi offsetTop – so bố cục ở chế độ đó do display-stability đảm nhận (đo theo ô trang)
    if (!(await page.locator('.mp-wrap.on').count())) expect.equal(await lay(), base, `bố cục ở ${await pct()}% trùng 100%`);
  }
  const sz = await page.evaluate(() => { const d = document.querySelector('.body-ed')?.closest('.doc'); if (!d) return [0, document.body.className + ' ' + location.hash]; const r = d.getBoundingClientRect(); return [r.width / d.offsetWidth, d.closest('.writer-scroll')?.scrollWidth]; });
  expect.ok(Math.abs(sz[0] - (await pct()) / 100) < 0.01, `tài liệu được phóng đúng tỉ lệ (${JSON.stringify(sz)})`);
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' })));

  await page.waitForTimeout(150);

  step('Menu Xem › Phóng to/Thu nhỏ của vỏ (sự kiện po-zoom) thu phóng tài liệu đang mở');
  const z1 = await pct();
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 10 }))); await page.waitForTimeout(100);
  expect.equal(await pct(), z1 + 10);
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' }))); await page.waitForTimeout(100);
  expect.equal(await pct(), 100);

  step('Chụm hai ngón trên bàn di chuột MacBook (wheel + ctrlKey, bước nhỏ lẻ, ~120 sự kiện/giây): phóng liền mạch, mỗi khung hình vẽ lại tối đa một lần');
  const pinch = (dy, n) => page.evaluate(async ({ dy, n }) => {
    const t = document.querySelector('.body-ed'); const r = t.getBoundingClientRect();
    let frames = 0, changes = 0, last = document.querySelector('.st-pct').textContent; let on = true;
    const mo = new MutationObserver(() => { const v = document.querySelector('.st-pct').textContent; if (v !== last) { changes++; last = v; } });
    mo.observe(document.querySelector('.st-pct'), { childList: true, characterData: true, subtree: true });
    const tick = () => { frames++; if (on) requestAnimationFrame(tick); }; requestAnimationFrame(tick);
    const seen = [];
    for (let i = 0; i < n; i++) {
      t.dispatchEvent(new WheelEvent('wheel', { deltaY: dy, ctrlKey: true, bubbles: true, cancelable: true, clientX: r.left + 50, clientY: r.top + 20 }));
      if (i % 2) await new Promise((ok) => setTimeout(ok, 8)); // 2 sự kiện mỗi ~8 ms
      seen.push(parseInt(document.querySelector('.st-pct').textContent, 10));
    }
    await new Promise((ok) => setTimeout(ok, 120)); on = false; mo.disconnect();
    return { end: parseInt(document.querySelector('.st-pct').textContent, 10), changes, frames, seen };
  }, { dy, n });
  const p1 = await pinch(-1.7, 60);
  expect.ok(p1.end > 100 && p1.end % 10 !== 0, `chụm mở: thu phóng liền mạch (không nhảy bậc 10%) – ${p1.end}%`);
  expect.ok(Math.abs(p1.end - 100 * Math.exp(1.7 * 60 / 100)) <= 3, `tỉ lệ đúng theo độ chụm (${p1.end}%)`);
  expect.ok(p1.changes <= p1.frames + 1, `vẽ lại tối đa mỗi khung hình một lần (${p1.changes} lần / ${p1.frames} khung)`);
  const p2 = await pinch(1.7, 60);
  expect.ok(Math.abs(p2.end - 100) <= 2, `chụm lại trở về ~100% (${p2.end}%)`);
};
