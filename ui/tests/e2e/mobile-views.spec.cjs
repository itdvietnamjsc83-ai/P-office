/* Góp ý 20/12/2026 (APK 1.0.11, màn trong Z Fold):
   - Chế độ đọc chỉ hiện một góc trang (trang cao bằng chữ, thanh Chế độ đọc che đầu trang) → trang cao ít nhất bằng khung nhìn, chữ không bị che;
   - Bố cục web không hiện trang (bề rộng 0 khi thu phóng ≠ 100%) → trang rộng theo khung nhìn ở mọi mức thu phóng;
   - Cỡ giao diện A+ đẩy chữ ra ngoài màn hình → tự lùi về cỡ lớn nhất vừa màn hình, khóa nút A+.
   Kiểm cả bản máy tính (Chế độ đọc, Bố cục web dùng chung). */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const open = async (vp, ff) => {
    const ctx = await browser.newContext({ viewport: vp, hasTouch: !!ff });
    const page = await ctx.newPage();
    await page.goto(baseURL + (ff ? '?ff=' + ff : ''));
    await page.waitForSelector('.launch-writer');
    await page.locator('.launch-writer').first().click();
    await page.waitForSelector('.body-ed');
    await page.waitForTimeout(500);
    return { ctx, page };
  };
  const box = (page, sel) => page.evaluate((s) => { const pg = document.querySelector('.doc-host:not([hidden]) .body-sec .page, .doc-host:not([hidden]) .page'); const e = s === '.writer-scroll' ? pg.closest('.writer-scroll') : document.querySelector('.doc-host:not([hidden]) ' + s); const r = e.getBoundingClientRect(); return { x: r.x, y: r.y, w: r.width, h: r.height, b: r.bottom }; }, sel);

  /** 25/12: thanh Chế độ đọc của bản máy tính rộng 1046 px (Nhận xét, Theo dõi, Chấp nhận…) tràn hai bên màn trong 884 px và điện thoại
      412 px → trên cảm ứng thanh nằm gọn trong màn (vuốt ngang để tới lệnh rà soát), tên chế độ + lật màn + Thoát thấy ngay không cần vuốt */
  const readBarFits = async (page, who) => {
    const r = await page.evaluate(() => {
      const bar = document.querySelector('.read-bar'), b = bar.getBoundingClientRect();
      const vis = (sel) => { const e = bar.querySelector(sel); if (!e) return false; const q = e.getBoundingClientRect(); return q.left >= b.left - 0.5 && q.right <= b.right + 0.5 && getComputedStyle(e).display !== 'none'; };
      return { l: b.left, r: b.right, vw: innerWidth, at: vis('.read-at'), prev: vis('button[aria-label="Màn trước"]'), next: vis('button[aria-label="Màn sau"]'), exit: vis('button:last-child'), lead: [...bar.querySelectorAll('span.muted')].some((e) => getComputedStyle(e).display !== 'none'), n: bar.querySelectorAll('button').length };
    });
    expect.ok(r.l >= 0 && r.r <= r.vw + 0.5, who + ': thanh Chế độ đọc nằm gọn trong màn: ' + Math.round(r.l) + '…' + Math.round(r.r) + ' / ' + r.vw);
    expect.ok(r.at && r.prev && r.next && r.exit, who + ': thấy ngay Màn x / y, hai nút lật màn và Thoát');
    expect.ok(!r.lead && r.n >= 9, who + ': bỏ chữ dẫn, vẫn còn đủ lệnh rà soát (' + r.n + ' nút)');
  };
  for (const [vp, ff] of [[{ width: 884, height: 1030 }, 'tablet'], [{ width: 1366, height: 900 }, null]]) {
    const { ctx, page } = await open(vp, ff);
    const who = ff ? 'Màn trong' : 'Máy tính';
    step(who + ': Chế độ đọc – trang đầy khung nhìn, thanh đọc không che trang');
    await page.locator('.st-view[title="Chế độ đọc"]').click();
    await page.waitForTimeout(400);
    const sc = await box(page, '.writer-scroll');
    const pg = await box(page, '.page');
    expect.ok(pg.h >= sc.h * 0.8, 'trang cao gần bằng khung nhìn: ' + pg.h + ' / ' + sc.h);
    const bar = await page.locator('.read-bar').boundingBox();
    expect.ok(bar.y + bar.height <= pg.y + 2, 'thanh Chế độ đọc nằm trên trang, không che');
    if (ff) await readBarFits(page, who);
    await page.keyboard.press('Escape');
    step(who + ': Bố cục web – trang rộng theo khung nhìn, cả khi thu phóng 55%');
    await page.locator('.st-view[title="Bố cục web"]').click();
    await page.waitForTimeout(300);
    let w = await box(page, '.page');
    const scw = await box(page, '.writer-scroll');
    expect.ok(w.w > scw.w * 0.8, 'trang web rộng: ' + w.w);
    await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: -45 })));
    await page.waitForTimeout(400);
    w = await box(page, '.page');
    const sc2 = await box(page, '.writer-scroll');
    expect.ok(w.w > sc2.w * 0.8 && w.w <= sc2.w, 'thu phóng 55%: trang vẫn rộng theo khung nhìn: ' + w.w + ' / ' + sc2.w);
    await ctx.close();
  }

  step('Điện thoại 412 px: Xem › Chế độ đọc – trang vừa màn, thanh đọc nằm gọn, nút Màn sau lật sang màn 2');
  {
    const { ctx, page } = await open({ width: 412, height: 892 }, 'phone');
    // tài liệu đủ dài để có nhiều màn đọc
    await page.evaluate(() => { const ed = document.querySelector('.body-ed'); for (let i = 0; i < 60; i++) { const q = document.createElement('p'); q.textContent = `Đoạn ${i + 1}: Dự án đầu tư nền tảng phát triển hệ thống ứng dụng quản lý điều hành phục vụ chuyển đổi số, nội dung thử Chế độ đọc trên điện thoại.`; ed.appendChild(q); } ed.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' })); });
    await page.waitForTimeout(600);
    // độ thu phóng đọc từ transform của .doc (nút thu phóng ẩn cùng giao diện khi vào Chế độ đọc)
    const zPct = () => page.evaluate(() => { const d = document.querySelector('.doc-host:not([hidden]) .doc'); return Math.round(new DOMMatrix(getComputedStyle(d).transform).a * 100) + '%'; });
    const z0 = parseInt(await zPct());
    expect.ok(z0 < 100, 'bố cục in trên điện thoại thu nhỏ cho vừa bề rộng: ' + z0 + '%');
    await page.locator('.m-bar button.m-tab', { hasText: /^Xem$/ }).tap();
    await page.locator('.m-sheet button[title^="Chế độ đọc"]').first().tap();
    await page.waitForTimeout(600);
    expect.equal(await zPct(), '100%', 'Chế độ đọc hiện chữ ở 100 % (cột chữ rộng bằng màn)');
    const pg = await box(page, '.page');
    expect.ok(pg.x >= 0 && pg.x + pg.w <= 412.5, 'trang nằm trong màn: ' + pg.x + '+' + pg.w);
    await readBarFits(page, 'Điện thoại');
    const at0 = await page.locator('.read-bar .read-at').textContent();
    await page.locator('.read-bar button[aria-label="Màn sau"]').tap();
    await page.waitForTimeout(400);
    const at1 = await page.locator('.read-bar .read-at').textContent();
    expect.ok(/Màn 1 \//.test(at0) && /Màn 2 \//.test(at1), 'lật màn: ' + at0 + ' → ' + at1);
    await page.locator('.read-bar > button:last-child').tap(); // Thoát
    await page.waitForTimeout(500);
    expect.equal(parseInt(await zPct()), z0, 'thoát Chế độ đọc: trả lại độ thu phóng cũ');
    await ctx.close();
  }

  step('Màn trong 884 px: A+ dừng ở cỡ lớn nhất vừa màn hình, không có chữ nào tràn ra ngoài');
  const { ctx, page } = await open({ width: 884, height: 1030 }, 'tablet');
  await page.locator('.sz-btn[aria-label="Cỡ giao diện"]').click(); // mở bảng cỡ giao diện
  const aplus = page.locator('button[aria-label="Phóng to giao diện"]');
  for (let i = 0; i < 6 && !(await aplus.isDisabled()); i++) { await aplus.click(); await page.waitForTimeout(250); }
  const ui = +(await page.evaluate(() => localStorage.getItem('poffice.uiScale')));
  expect.ok(ui >= 110 && ui < 150, 'cỡ giao diện dừng ở mức vừa màn hình: ' + ui);
  expect.ok(await aplus.isDisabled(), 'nút A+ bị khóa');
  const fit = await page.evaluate(() => { const sb = document.querySelector('.statusbar'), sl = sb.querySelector('.st-left'), sr = sb.querySelector('.st-right'); return sr.getBoundingClientRect().right <= sb.getBoundingClientRect().right + 1 && sl.scrollWidth <= sl.clientWidth + 1; });
  expect.ok(fit, 'thanh trạng thái hiện đủ');
  step('Mở rộng màn hình (1280 px) → A+ mở lại; thu về 884 px → tự lùi cỡ vừa màn hình');
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.waitForTimeout(400);
  expect.ok(!(await aplus.isDisabled()), 'màn rộng: A+ dùng được');
  await aplus.click(); await page.waitForTimeout(250);
  await page.setViewportSize({ width: 884, height: 1030 });
  await page.waitForTimeout(600);
  const ui2 = +(await page.evaluate(() => localStorage.getItem('poffice.uiScale')));
  expect.ok(ui2 <= ui, 'thu màn hình: cỡ giao diện tự lùi về ' + ui2);
  step('Không bao giờ tự thu nhỏ dưới 100%');
  await page.evaluate(() => localStorage.setItem('poffice.uiScale', '100'));
  await page.setViewportSize({ width: 600, height: 960 });
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-ui-scale', { detail: 100 })));
  await page.waitForTimeout(500);
  expect.equal(await page.evaluate(() => localStorage.getItem('poffice.uiScale')), '100');
  await ctx.close();

  for (const [W, u] of [[884, 90], [680, 90], [680, 100]]) {
    step('Màn trong ' + W + ' px, cỡ ' + u + '%: vào Xem trước khi in – thanh trạng thái và cỡ giao diện không đổi');
    const { ctx: c2, page: p2 } = await open({ width: W, height: 1030 }, 'tablet');
    await p2.evaluate((x) => window.dispatchEvent(new CustomEvent('po-ui-scale', { detail: x })), u);
    await p2.evaluate((x) => localStorage.setItem('poffice.uiScale', String(x)), u);
    await p2.waitForTimeout(300);
    const st = () => p2.evaluate(() => { const sb = document.querySelector('.doc-host:not([hidden]) .statusbar') || document.querySelector('.statusbar'); return { h: Math.round(sb.getBoundingClientRect().height), fs: getComputedStyle(sb).fontSize, ui: localStorage.getItem('poffice.uiScale') }; });
    const before = await st();
    await p2.locator('.st-view[title^="Xem trước khi in"]').click();
    await p2.waitForTimeout(500);
    const after = await st();
    expect.equal(JSON.stringify(after), JSON.stringify(before), 'thanh trạng thái giữ nguyên khi Xem trước khi in');
    expect.ok(!(await p2.locator('.st-esc').isVisible()), 'máy cảm ứng không ghi "Esc để đóng"');
    await c2.close();
  }
};
