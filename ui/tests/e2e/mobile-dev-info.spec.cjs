/* 26/12/2026 – Thông tin nhà phát triển, logo ITD trên điện thoại, màn trong máy gập, DeX: thanh dưới Trang chủ, nút sau thẻ Xem và Tệp › Thông tin phần mềm; liên kết mở ứng dụng ngoài,
   máy thiếu ứng dụng nhận thì báo chứ không thay giao diện. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.addInitScript(() => {
    if (location.protocol === 'about:') return;
    window.__poMobile = true; window.__urls = []; window.__noApp = false; window.__opened = 0; window.open = () => { window.__opened++; return null; };
    window.PoAndroid = { print() {}, takeIntentUri: () => null, isDesktopMode: () => innerWidth > 1000, density: () => devicePixelRatio };
    const any = new Proxy({}, { get: () => async () => () => {} });
    window.__TAURI__ = { core: { invoke: async (k) => (/take_pending/.test(k) ? [] : null) }, opener: { openUrl: async (u) => { window.__urls.push(u); if (window.__noApp) throw 'No Activity found'; } }, dialog: {}, event: { listen: async () => () => {} }, window: { getCurrentWindow: () => any }, webview: { getCurrentWebview: () => any } };
  });
  for (const [ten, w, h] of [['điện thoại', 360, 780], ['màn ngoài', 344, 882], ['màn trong', 712, 829], ['DeX', 1920, 1000]]) {
    step(ten + ': thanh dưới Trang chủ, nút cuối dải thẻ và mục trong Tệp đủ thông tin, không tràn');
    await page.setViewportSize({ width: w, height: h }); await page.goto('about:blank'); await page.goto(baseURL);
    const see = async (root) => {
      const el = page.locator(root + ' .dev-info'); await el.scrollIntoViewIfNeeded();
      const r = await el.evaluate((e) => { const b = e.getBoundingClientRect(); return { img: e.querySelector('img').naturalWidth, over: e.scrollWidth - e.clientWidth, l: b.left, r: innerWidth - b.right, t: e.innerText + [...e.querySelectorAll('.dev-link')].map((x) => x.getAttribute('aria-label')), small: innerWidth < 1000 ? [...e.querySelectorAll('.dev-link')].filter((x) => x.getBoundingClientRect().height < 36).length : 0, dlg: (() => { const d = e.closest('.dlg'); if (!d) return true; const q = d.getBoundingClientRect(); return q.top >= 0 && q.bottom <= innerHeight + 1 && q.left >= 0 && q.right <= innerWidth + 1; })() }; });
      expect.ok(r.img > 0 && r.over <= 0 && r.l >= 0 && r.r >= 0 && r.dlg && !r.small, ten + ' ' + root + JSON.stringify({ ...r, t: '' })); expect.ok(/ITD Việt Nam/.test(r.t) && /0988095867/.test(r.t));
      // dòng lưu ý bản thử nghiệm (27/12) hiện đủ chữ, không đè lên tên công ty và hàng liên kết
      const o = await el.evaluate((e) => { const q = (s) => { const x = document.createRange(); x.selectNodeContents(e.querySelector(s)); return x.getBoundingClientRect(); }; const n = q('.dev-note'), hit = (a) => a.left < n.right - 1 && a.right > n.left + 1 && a.top < n.bottom - 1 && a.bottom > n.top + 1; return { t: e.querySelector('.dev-note').textContent, in: n.left >= 0 && n.right <= innerWidth && n.bottom <= innerHeight + 1, hit: ['b:not(.dev-note)', '.dev-links', '.dev-logo'].filter((s) => hit(e.querySelector(s).getBoundingClientRect())) }; });
      expect.ok(/^Bản thử nghiệm chỉ phát hành nội bộ/.test(o.t) && o.in && !o.hit.length, ten + ' ' + root + ' ' + JSON.stringify(o));
    };
    await see('.po-center');
    const bar = await page.locator('.dev-info.bar').evaluate((e) => ({ h: e.offsetHeight, gap: Math.round(e.closest('.po-center').parentElement.getBoundingClientRect().bottom - e.getBoundingClientRect().bottom) }));
    expect.ok(bar.gap === 0 && bar.h <= 110, ten + ': thanh thấp, sát đáy ' + JSON.stringify(bar));
    await page.locator('.dev-info.bar .dev-app .btn').click(); await see('.dlg'); await page.locator('.dlg-foot .btn.primary').click();
    // điện thoại, màn trong không có nút Trợ giúp ở hàng thẻ: hướng dẫn mở từ bảng Thông tin phần mềm
    await page.locator('.dev-info.bar .dev-app .btn').click(); await page.locator('.dlg-foot .btn', { hasText: 'Hướng dẫn sử dụng' }).click(); await page.locator('.guide nav button', { hasText: 'Cài đặt' }).first().click();
    const gd = await page.locator('.dlg').evaluate((e) => { const r = e.getBoundingClientRect(), b = e.querySelector('.guide-body'); return [r.left >= 0 && r.right <= innerWidth && r.top >= 0 && r.bottom <= innerHeight, b.scrollWidth <= b.clientWidth, b.innerText.includes('.apk')]; });
    expect.deepEqual(gd, [true, true, true], ten); await page.locator('.dlg-foot .btn.primary').click();
    expect.ok(await page.locator('.po-center .tpl').evaluateAll((l) => l.every((e) => e.getBoundingClientRect().width >= 120)), ten + ': mẫu tài liệu không bị bóp hẹp');
    await page.locator('.launch-writer').click(); await page.locator('.doc-host:not([hidden]) .body-ed').waitFor();
    await page.locator('.doc-host:not([hidden]) :is(.tab-info, .tab.info, .m-tab.info)').click(); await see('.dlg'); await page.locator('.dlg-foot .btn.primary').click();
    await page.getByText('Tệp', { exact: true }).filter({ visible: true }).first().click();
    // trang Tệp: máy tính bảng, DeX ở cột trái trên nút Đóng; điện thoại ở thanh dưới; không đè lên mục nào
    await see(w < 600 ? '.backstage' : '.bs-nav');
    const lay = await page.locator('.backstage').evaluate((e) => { const d = e.querySelector('.dev-info').getBoundingClientRect(), n = e.querySelector('.bs-main').getBoundingClientRect(); return { n: e.querySelectorAll('.dev-info').length, foot: Math.round(innerHeight - d.bottom), clear: n.bottom <= d.top + 1 || n.left >= d.right - 1, main: n.height }; });
    expect.ok(lay.n === 1 && lay.clear && lay.main > 400 && (w >= 600 || lay.foot === 0), ten + JSON.stringify(lay));
    const b = page.locator('.bs-nav button', { hasText: 'Thông tin phần mềm' }); await b.scrollIntoViewIfNeeded(); await b.click(); await see('.dlg');
  }
  step('liên kết gọi ứng dụng ngoài; thiếu ứng dụng thì báo');
  await page.locator('.dlg .dev-link').first().click(); expect.equal((await page.evaluate(() => window.__urls)).join(), 'https://zalo.me/0988095867');
  await page.evaluate(() => { window.__noApp = true; }); await page.locator('.dlg .dev-link').nth(1).click(); await page.locator('.toast', { hasText: 'Máy chưa có ứng dụng' }).waitFor();
  expect.equal(await page.evaluate(() => window.__opened), 0);
};
