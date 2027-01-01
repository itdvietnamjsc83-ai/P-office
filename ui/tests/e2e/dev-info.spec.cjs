/* 26/12/2026 – Thông tin nhà phát triển và logo ITD: Trang chủ, nút và bảng Thông tin phần mềm */
const VER = require('../../package.json').version;
module.exports = async ({ page, baseURL, expect, step }) => {
  const check = async (root) => {
    const el = page.locator(root + ' .dev-info'); await el.waitFor();
    const t = await el.innerText();
    for (const s of ['Công ty cổ phần Công nghệ ITD Việt Nam', 'Zalo 0988095867', 'vanthu.itdvn@gmail.com', 'itdvietnam.com.vn', 'Bản thử nghiệm chỉ phát hành nội bộ, chịu trách nhiệm khi phát tán rộng rãi']) expect.ok(t.includes(s), `${root}: thiếu “${s}”`);
    const r = await el.evaluate((e) => { const i = e.querySelector('img'), b = e.getBoundingClientRect(); return { w: i.naturalWidth, bg: getComputedStyle(i.parentElement).backgroundColor, over: e.scrollWidth - e.clientWidth, right: b.right - innerWidth }; });
    expect.ok(r.w > 0, 'logo hiện được'); expect.equal(r.bg, 'rgb(255, 255, 255)'); expect.ok(r.over <= 0 && r.right <= 0, 'không tràn ' + JSON.stringify(r));
  };
  await page.addInitScript(() => { window.__urls = []; window.open = (u) => { window.__urls.push(u); return null; }; });
  await page.goto(baseURL);
  step('Trang chủ: khối Nhà phát triển, bấm mở Zalo, thư, trang web');
  await check('.po-center');
  for (const b of await page.locator('.po-center .dev-link').all()) await b.click();
  expect.equal((await page.evaluate(() => window.__urls)).join(' '), 'https://zalo.me/0988095867 mailto:vanthu.itdvn@gmail.com https://itdvietnam.com.vn');
  step('Mở phần mềm không tự hiện bảng thông tin; thanh nhà phát triển nằm sát đáy, đứng yên khi cuộn');
  expect.equal(await page.locator('.dlg').count(), 0); expect.ok((await page.locator('.dev-info.bar').innerText()).includes('Phiên bản ' + VER)); expect.equal(await page.locator('.center-top').evaluate((e) => e.offsetHeight), 56);
  const gap = () => page.evaluate(() => { const h = document.querySelector('.po-center').parentElement; return Math.round(h.getBoundingClientRect().bottom - document.querySelector('.dev-info.bar').getBoundingClientRect().bottom); });
  expect.equal(await gap(), 0); await page.evaluate(() => { document.querySelector('.po-center').parentElement.scrollTop = 1e4; }); expect.equal(await gap(), 0);
  await page.locator('.dev-info.bar .btn').click(); await page.locator('.dlg .about-facts').waitFor(); await page.keyboard.press('Escape');
  step('Màn hình hẹp và giao diện tối: không tràn, logo vẫn trên nền trắng');
  const vp = page.viewportSize();
  await page.locator('.center-top [title="Giao diện sáng/tối"]').click();
  await page.setViewportSize({ width: 360, height: 740 }); await check('.po-center');
  await page.setViewportSize(vp); await page.locator('.center-top [title="Giao diện sáng/tối"]').click();
  step('Menu hệ điều hành › Giới thiệu: mở hộp, Đóng và Esc đều đóng');
  const about = () => page.evaluate(() => window.dispatchEvent(new Event('po-about')));
  await about(); await check('.dlg'); await page.locator('.dlg-foot .btn').click(); await page.waitForSelector('.dlg', { state: 'detached' });
  await about(); await check('.dlg'); await page.keyboard.press('Escape'); await page.waitForSelector('.dlg', { state: 'detached' });
  step('Ba ứng dụng: nút Thông tin phần mềm sau thẻ Xem, tên thẻ không bị cắt ở các bề rộng, tên tệp còn chỗ hiện, không nút nào bị đè');
  for (const app of ['writer', 'sheet', 'slide']) {
    await page.locator('.doc-tab.home').click(); await page.locator('.launch-' + app).click();
    const host = page.locator('.doc-host:not([hidden])'), b = host.locator('.tab-info'); await b.waitFor();
    for (const width of [1920, 1881, 1701, 1500, 1440, 1331, 1280, 1181, 1100]) {
      await page.setViewportSize({ width, height: 800 }); await page.waitForTimeout(80);
      const bad = await host.locator('nav.tabs').evaluate((n) => { const i = n.querySelector('.tab-info').getBoundingClientRect(), t = [...n.querySelectorAll('.tab')]; return [...t.filter((x) => x.scrollWidth > x.clientWidth + 1 || (i.width && x.getBoundingClientRect().right > i.left + 1)).map((x) => x.textContent), ...[...n.querySelectorAll('.pill')].filter((x) => { const r = x.getBoundingClientRect(), e = r.width && document.elementFromPoint(r.left + 3, r.top + r.height / 2); return e && !x.contains(e); }).map((x) => x.title + ' bị che'), ...(n.querySelector('.tb-mid').offsetWidth < 45 ? ['tên tệp hết chỗ'] : []), ...(i.right > innerWidth || n.scrollWidth > n.clientWidth + 1 ? ['tràn hàng'] : [])]; });
      expect.equal(bad.join(), '', `${app} ${width}px`);
      const hid = await host.locator('nav.tabs').evaluate((n) => [...n.querySelectorAll('button')].filter((x) => { const r = x.getBoundingClientRect(); return r.width && !x.contains(document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2)); }).map((x) => x.title || x.textContent));
      expect.equal(hid.join(), '', `${app} ${width}px: nút bị ô khác đè, bấm không ăn`);
    }
    await page.setViewportSize({ width: 1366, height: 800 }); await b.click(); await check('.dlg'); expect.ok((await page.locator('.dlg').innerText()).includes(VER)); await page.keyboard.press('Escape'); await page.waitForSelector('.dlg', { state: 'detached' });
  }
  step('Trang Tệp: khối nhà phát triển ngay trên nút Đóng; cửa sổ thấp thì cột cuộn được, không đè lên mục nào');
  await page.locator('.doc-host:not([hidden]) .tab.file').click();
  for (const height of [900, 480]) {
    await page.setViewportSize({ width: 1366, height }); await check('.bs-nav');
    const r = await page.locator('.bs-nav').evaluate((n) => { const k = [...n.children].filter((x) => x.offsetHeight).map((x) => x.getBoundingClientRect()); n.scrollTop = 1e4; const l = n.lastElementChild.getBoundingClientRect(), d = n.querySelector('.dev-info'); return { over: k.some((q, i) => i && q.top < k[i - 1].bottom - 1), last: l.bottom <= innerHeight + 1, next: d.nextElementSibling.textContent.trim(), cut: [...d.querySelectorAll('.dev-link, b')].some((x) => x.scrollWidth > x.clientWidth + 1 || x.getBoundingClientRect().right > d.getBoundingClientRect().right - 4) }; });
    expect.equal(JSON.stringify(r), '{"over":false,"last":true,"next":"Đóng","cut":false}');
  }
  await page.setViewportSize({ width: 1366, height: 800 });
  step('Tệp › Thông tin phần mềm'); await page.locator('.bs-nav button', { hasText: 'Thông tin phần mềm' }).click(); await check('.dlg');
};
