/* Giữ các góp ý chung không bị hỏng lại (27/12/2026 – người dùng yêu cầu mọi lần sửa đều phải có kịch bản canh):
   mục 1 menu đóng khi bấm lại nút hoặc bấm ra ngoài; mục 4 danh sách Gần đây không ghi lặp;
   W71 chữ giao diện đen; W73 tiêu đề gộp vào hàng thẻ (không còn thanh menu riêng) – cả Writer, Sheet, Slide. */
const H = '.doc-host:not([hidden])';
const APPS = [['Writer', 'writer', '.body-ed'], ['Sheet', 'sheet', 'td[data-a]'], ['Slide', 'slide', '.slide-stage .slide']];
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.setViewportSize({ width: 1600, height: 900 });
  step('Trang chủ để yên 1,5 giây: danh sách Gần đây không ghi vào bộ nhớ lặp đi lặp lại');
  await page.addInitScript(() => { window.__ghi = 0; const f = Storage.prototype.setItem; Storage.prototype.setItem = function (...a) { window.__ghi++; return f.apply(this, a); }; });
  await page.goto(baseURL); await page.waitForSelector('button.launch.launch-writer'); await page.waitForTimeout(500);
  const g0 = await page.evaluate(() => window.__ghi); await page.waitForTimeout(1500);
  expect.ok((await page.evaluate(() => window.__ghi)) - g0 <= 2, 'có vòng lặp ghi bộ nhớ');

  for (const [ten, hash, ready] of APPS) {
    await page.goto('about:blank'); await page.goto(baseURL + '#' + hash); await page.waitForSelector(`${H} ${ready}`); await page.waitForTimeout(400);
    step(`${ten}: mỗi menu ở Trang đầu mở được, bấm lại nút thì đóng, bấm ra ngoài cũng đóng`);
    const car = page.locator(`${H} .ribbon .rb-caret, ${H} .ribbon .rb-btn.has-menu`);
    const n = await car.count(); expect.ok(n >= 3, `${ten} có menu`);
    const pop = () => page.locator('.pop-menu').count();
    let done = 0;
    for (let i = 0; i < n; i++) {
      const b = car.nth(i); if (!(await b.isVisible()) || !(await b.isEnabled())) continue;
      const t = await b.getAttribute('title');
      await b.click(); await page.waitForTimeout(60); if (!(await pop())) continue; // nút mở bảng khác, không phải menu
      await b.click(); await page.waitForTimeout(60); expect.equal(await pop(), 0, `${ten} “${t}”: bấm lại phải đóng menu`);
      await b.click(); await page.waitForTimeout(60); expect.ok(await pop(), `${ten} “${t}”: mở lại được`);
      const c = await page.locator(H + ' .status, ' + H + ' .statusbar').first().boundingBox();
      if (c) await page.mouse.click(c.x + c.width / 2, c.y + c.height / 2); else await page.mouse.click(800, 860);
      await page.waitForTimeout(60); expect.equal(await pop(), 0, `${ten} “${t}”: bấm ra ngoài phải đóng menu`);
      done++;
    }
    expect.ok(done >= 3, `${ten}: thử được ${done} menu`);
    step(`${ten}: chữ trên Ribbon màu đen; không có thanh menu riêng phía trên`);
    const xam = await page.evaluate((H) => [...document.querySelectorAll(`${H} .ribbon button:not(:disabled) .rb-label, ${H} .cells thead th`)].filter((e) => e.getClientRects().length && !e.closest('.on, .active, .pill, .hl')).map((e) => [e.textContent.trim(), getComputedStyle(e).color]).filter(([t, c]) => t && c !== 'rgb(0, 0, 0)').slice(0, 5), H);
    expect.deepEqual(xam, [], `${ten}: chữ không đen`);
    const top = await page.evaluate((H) => { const a = document.querySelector(`${H} nav.tabs`).getBoundingClientRect(); return [a.top, document.querySelectorAll('.menubar, .titlebar').length]; }, H);
    expect.ok(top[0] < 50 && top[1] === 0, `${ten}: hàng thẻ nằm ngay dưới thẻ tài liệu ${top}`);
  }
};
