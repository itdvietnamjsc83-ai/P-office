/* Slide, máy chậm: kéo hình rồi Hoàn tác phải về đúng chỗ ban đầu trong một bước */
module.exports = async ({ page, baseURL, expect }) => {
  await page.setViewportSize({ width: 1440, height: 860 }); await page.goto(baseURL + '#slide'); await page.waitForSelector('.slide-stage .slide'); await page.click('.thumbs .thumb >> nth=1'); await page.waitForTimeout(200);
  const s = '.slide-stage .slide > .sl-shape'; const X = () => page.$eval(s, (e) => e.style.left);
  const cdp = await page.context().newCDPSession(page); await cdp.send('Emulation.setCPUThrottlingRate', { rate: 12 });
  let bad = 0;
  for (let i = 0; i < 6; i++) {
    const x0 = await X();
    // chuỗi sự kiện dồn dập như khi máy bận
    await page.evaluate((s) => { const e = document.querySelector(s), r = e.getBoundingClientRect(), x = r.x + r.width / 2, y = r.y + 6; const f = (t, k, n) => t.dispatchEvent(new MouseEvent(n, { bubbles: true, clientX: x - k, clientY: y, button: 0, buttons: 1 })); f(e, 0, 'mousedown'); return new Promise((ok) => { let k = 0; const go = () => { k += 10; f(window, k, 'mousemove'); if (k < 60) setTimeout(go, 25); else { f(window, k, 'mouseup'); ok(); } }; go(); }); }, s);
    await page.waitForTimeout(400); const x1 = await X(); await page.keyboard.press('Control+z'); await page.waitForTimeout(400); const x2 = await X();
    if (x2 !== x0 || x1 === x0) { bad++; console.log(x0, x1, x2); }
    if (x2 !== x0) for (let q = 0; q < 6 && (await X()) !== x0; q++) { await page.keyboard.press('Control+z'); await page.waitForTimeout(200); }
  }
  await cdp.send('Emulation.setCPUThrottlingRate', { rate: 1 }); expect.equal(bad, 0);
};
