/* 26/12/2026 – Thông tin nhà phát triển và logo ITD: Trang chủ, hộp Giới thiệu (nút Trợ giúp, trang Tệp, menu hệ điều hành) */
const VER = require('../../package.json').version;
module.exports = async ({ page, baseURL, expect, step }) => {
  const check = async (root) => {
    const el = page.locator(root + ' .dev-info'); await el.waitFor();
    const t = await el.innerText();
    for (const s of ['Công ty cổ phần Công nghệ ITD Việt Nam', 'Zalo 0988095867', 'vanthu.itdvn@gmail.com', 'itdvietnam.com.vn', 'Phiên bản ' + VER]) expect.ok(t.includes(s), `${root}: thiếu “${s}”`);
    const r = await el.evaluate((e) => { const i = e.querySelector('img'), b = e.getBoundingClientRect(); return { w: i.naturalWidth, bg: getComputedStyle(i.parentElement).backgroundColor, over: e.scrollWidth - e.clientWidth, right: b.right - innerWidth }; });
    expect.ok(r.w > 0, 'logo hiện được'); expect.equal(r.bg, 'rgb(255, 255, 255)'); expect.ok(r.over <= 0 && r.right <= 0, 'không tràn ' + JSON.stringify(r));
  };
  await page.addInitScript(() => { window.__urls = []; window.open = (u) => { window.__urls.push(u); return null; }; });
  await page.goto(baseURL);
  step('Trang chủ: khối Nhà phát triển, bấm mở Zalo, thư, trang web');
  await check('.po-center');
  for (const b of await page.locator('.po-center .dev-link').all()) await b.click();
  expect.equal((await page.evaluate(() => window.__urls)).join(' '), 'https://zalo.me/0988095867 mailto:vanthu.itdvn@gmail.com https://itdvietnam.com.vn');
  step('Màn hình hẹp và giao diện tối: không tràn, logo vẫn trên nền trắng');
  const vp = page.viewportSize();
  await page.locator('.center-top [title="Giao diện sáng/tối"]').click();
  await page.setViewportSize({ width: 360, height: 740 }); await check('.po-center');
  await page.setViewportSize(vp); await page.locator('.center-top [title="Giao diện sáng/tối"]').click();
  step('Menu hệ điều hành › Giới thiệu: mở hộp, Đóng và Esc đều đóng');
  const about = () => page.evaluate(() => window.dispatchEvent(new Event('po-about')));
  await about(); await check('.dlg'); await page.locator('.dlg-foot .btn').click(); await page.waitForSelector('.dlg', { state: 'detached' });
  await about(); await check('.dlg'); await page.keyboard.press('Escape'); await page.waitForSelector('.dlg', { state: 'detached' });
  step('Writer: Tệp › Giới thiệu');
  await page.locator('.launch-writer').click(); await page.getByText('Tệp', { exact: true }).filter({ visible: true }).first().click();
  await page.locator('.bs-nav button', { hasText: 'Giới thiệu' }).click(); await check('.dlg');
};
