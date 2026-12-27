/* Giữ các góp ý của Slide không bị hỏng lại (27/12/2026): P5 nút Trình chiếu ở thanh trạng thái và cạnh Nhận xét chiếu ngay, Esc thoát;
   P4 ghi chú ẩn/hiện; P8 kéo đổi bề rộng ngăn hình thu nhỏ, nhớ sau khi mở lại, bấm đúp về mặc định; chuột phải đúng hình được bấm. */
const H = '.doc-host:not([hidden])';
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.setViewportSize({ width: 1500, height: 850 });
  await page.goto(baseURL + '#slide'); await page.waitForSelector(`${H} .slide-stage .slide`); await page.waitForTimeout(400);
  step('P5: nút Trình chiếu ở thanh trạng thái và nút cạnh Nhận xét đều chiếu, Esc quay lại soạn thảo');
  for (const b of ['.st-show', '.pill-show']) {
    await page.click(`${H} ${b}`); await page.waitForTimeout(500);
    const full = await page.evaluate(() => [...document.querySelectorAll('body *')].some((e) => { const r = e.getBoundingClientRect(), c = getComputedStyle(e); return c.position === 'fixed' && r.width >= innerWidth - 2 && r.height >= innerHeight - 2 && c.display !== 'none' && e.querySelector('.slide'); }));
    expect.ok(full, `${b}: trang chiếu phủ kín màn hình`);
    await page.keyboard.press('Escape'); await page.waitForSelector('.show', { state: 'detached', timeout: 4000 });
    expect.ok(await page.isVisible(`${H} .slide-stage .slide`), `${b}: Esc quay lại`);
  }
  step('P8: kéo mép ngăn hình thu nhỏ, hình to theo; nhớ khi mở lại; bấm đúp về mặc định');
  const w = () => page.$eval(`${H} .pane.thumbs`, (e) => Math.round(e.getBoundingClientRect().width));
  const tw = () => page.$eval(`${H} .pane.thumbs .thumb .slide, ${H} .pane.thumbs .thumb`, (e) => Math.round(e.getBoundingClientRect().width));
  const w0 = await w(), t0 = await tw(), sp = `${H} .pane-split[title*="trang chiếu"]`;
  const b = await page.locator(sp).boundingBox(); await page.mouse.move(b.x + b.width / 2, 400); await page.mouse.down(); await page.mouse.move(b.x + 100, 400, { steps: 5 }); await page.mouse.up(); await page.waitForTimeout(200);
  const w1 = await w(); expect.ok(w1 >= w0 + 80, `${w0} → ${w1}`); expect.ok((await tw()) >= t0 + 60, 'hình thu nhỏ to theo');
  await page.reload(); await page.waitForSelector(`${H} .slide-stage .slide`); await page.waitForTimeout(400); expect.equal(await w(), w1, 'nhớ bề rộng');
  await page.dblclick(sp); await page.waitForTimeout(150); expect.equal(await w(), w0, 'bấm đúp về mặc định');
  step('P4: nút Ghi chú ở thanh trạng thái ẩn và hiện ngăn ghi chú');
  const on = () => page.locator(`${H} .notes-pane`).count(); const n0 = await on();
  const nb = page.locator(`${H} .status button[title*="hi chú"], ${H} .statusbar button[title*="hi chú"], ${H} .st-view[title*="hi chú"]`).first();
  await nb.click(); expect.equal(await on(), 1 - n0); await nb.click(); expect.equal(await on(), n0);
};
