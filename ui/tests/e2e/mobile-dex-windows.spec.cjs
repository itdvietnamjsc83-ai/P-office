/* 31/12/2026 – Nhiều cửa sổ P.Office thật trên Samsung DeX (MainActivity.openWindow, WindowActivity). Vỏ giả mở cửa sổ thứ hai thật trong cùng trình duyệt
   (chung bộ nhớ, như các cửa sổ cùng tiến trình trên Android): cửa sổ mới, tách thẻ, đồng bộ hai chiều, kéo thẻ sang cửa sổ kia, mỗi tệp một cửa sổ, rút DeX. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const cx = await page.context().browser().newContext({ viewport: { width: 1360, height: 820 } }), errs = [];
  cx.on('page', (q) => { q.setDefaultTimeout(15000); q.on('pageerror', (e) => errs.push(e.message)); });
  await cx.addInitScript(() => {
    window.__poMobile = true; const first = !window.opener; window.__log = [];
    window.PoAndroid = {
      isDesktopMode: () => localStorage.getItem('t-dex') !== '0', takeIntentUri: () => null, keyboard: () => {}, density: () => window.devicePixelRatio,
      openWindow: (hash, title, w, h) => { window.__log.push([hash, title]); return !!window.open(location.pathname + location.search + '#' + hash, '_blank', `popup=yes,width=${w},height=${h}`); },
      closeWindow: () => { window.__log.push('close'); if (!first) window.close(); }, focusWindow: () => window.__log.push('focus'), windowTitle: (t) => { window.__title = t; },
      // hai cửa sổ cạnh nhau trên màn hình 2 điểm ảnh cho mỗi điểm CSS
      tileArea: () => '0,40,2720,1500', placeWindow: (x, y, w, h) => { window.__log.push(['place', x, y, w, h]); window.__b = [x, y, w, h].join(); }, unplaceWindow: () => { window.__log.push('unplace'); }, windowBounds: () => window.__b || '',
      windowPos: () => (first ? `0,0,${innerWidth * 2}` : `4000,100,${innerWidth * 2}`),
    };
  });
  const p = await cx.newPage(), H = '.doc-host:not([hidden]) ', url = baseURL + '?ff=desktop';
  const text = (q, re) => q.waitForFunction(([H, s]) => new RegExp(s).test(document.querySelector(H + '.body-ed')?.textContent || ''), [H, re.source]);
  const two = async (act) => { const [w] = await Promise.all([cx.waitForEvent('page'), act()]); return w; };

  step('nút Cửa sổ mới trên thanh thẻ mở một cửa sổ P.Office nữa');
  await p.goto(url); const c = await two(() => p.click('.dt-tools button[title="Cửa sổ mới"]')); await c.waitForSelector('.launch-writer'); await c.close();

  step('chuột phải thẻ › Mở trong cửa sổ riêng: nội dung chưa lưu sang cửa sổ mới, thẻ cũ đóng không hỏi');
  await p.click('.launch-writer'); await p.waitForSelector('.body-ed'); await p.click(H + '.body-ed'); await p.keyboard.type('Chữ chưa lưu trên DeX');
  await p.waitForSelector('.doc-tab.on:has-text("•")'); await p.click('.doc-tab.on', { button: 'right' });
  const w = await two(() => p.click('.pop-menu .pm-item:has-text("Mở trong cửa sổ riêng")')); await w.waitForSelector('.body-ed'); await text(w, /Chữ chưa lưu trên DeX/);
  await p.waitForFunction(() => !document.querySelector('.doc-tab:not(.home)')); expect.ok(!(await p.$('.dlg')));
  expect.ok(/P\.Office Writer|Writer/.test(await w.evaluate(() => window.__title)), 'cửa sổ có tên tệp trên thanh tiêu đề của DeX');

  step('kéo thẻ từ cửa sổ kia thả vào thanh thẻ của cửa sổ này (đúng tỉ lệ điểm ảnh); cửa sổ hết thẻ tự đóng');
  const strip = await p.locator('.doc-tabs').boundingBox(), t = await w.locator('.doc-tab:not(.home)').first().boundingBox();
  await w.mouse.move(t.x + 20, t.y + 10); await w.mouse.down(); await w.mouse.move(t.x + 50, t.y + 14, { steps: 3 });
  const gone = w.waitForEvent('close');
  // tọa độ màn hình muốn thả tới = (strip + 300) * 2; cửa sổ kia nằm ở 4000,100
  await w.evaluate(([sx, sy]) => { const el = document.querySelector('.doc-tab.dragging'), x = (sx - 4000) / 2, y = (sy - 100) / 2; for (const n of ['pointermove', 'pointerup']) el.dispatchEvent(new PointerEvent(n, { bubbles: true, clientX: x, clientY: y, screenX: 5, screenY: 5, pointerId: 1, buttons: n === 'pointerup' ? 0 : 1 })); }, [(strip.x + 300) * 2, (strip.y + strip.height / 2) * 2]);
  await text(p, /Chữ chưa lưu trên DeX/); await gone;
  expect.ok((await p.evaluate(() => window.__log)).includes('focus'), 'cửa sổ nhận thẻ được đưa lên trên');

  step('Writer › Xem › Cửa sổ mới: hai cửa sổ cùng tài liệu, sửa ở bên nào bên kia cũng đổi');
  await p.click(H + '.tabs button:text-is("Xem")');
  const w2 = await two(() => p.locator(H + '.ribbon button', { hasText: 'Cửa sổ mới' }).first().click()); await w2.waitForSelector('.body-ed'); await text(w2, /Chữ chưa lưu trên DeX/);
  await w2.click(H + '.body-ed'); await w2.keyboard.press('Control+End'); await w2.keyboard.type(' SỬA BÊN HAI'); await text(p, /SỬA BÊN HAI/);
  await p.click(H + '.body-ed'); await p.keyboard.press('Control+Home'); await p.keyboard.type('SỬA BÊN MỘT ');
  for (let i = 0; i < 20 && !(await w2.evaluate((H) => document.querySelector(H + '.body-ed').textContent.includes('SỬA BÊN MỘT'), H)); i++) { await w2.waitForTimeout(400); await w2.evaluate(() => window.dispatchEvent(new Event('blur'))); } // Playwright giữ tiêu điểm ở mọi trang; máy thật thì cửa sổ hai mất tiêu điểm khi gõ ở cửa sổ một
  await text(w2, /SỬA BÊN MỘT/); await w2.close();

  step('Sheet › Xem › Cửa sổ mới: số nhập ở cửa sổ hai hiện ở cửa sổ một');
  await p.click('.doc-tab.home'); await p.click('.launch-sheet'); await p.waitForSelector('.cells'); await p.click(H + '.tabs button:text-is("Xem")');
  const s2 = await two(() => p.locator(H + '.ribbon button', { hasText: 'Cửa sổ mới' }).first().click()); await s2.waitForSelector('.cells'); await s2.waitForTimeout(600);
  await s2.locator(H + '.namebox').fill('B30'); await s2.keyboard.press('Enter'); await s2.keyboard.type('987654'); await s2.keyboard.press('Enter');
  await p.locator(H + '.namebox').fill('B30'); await p.keyboard.press('Enter');
  await p.waitForFunction((H) => /987\.?654/.test(document.querySelector(H + '.cells').textContent), H); await s2.close();

  step('Chia màn hình với cửa sổ khác: hai cửa sổ thật tự xếp trái phải rồi trên dưới, cuộn cùng nhau, tắt thì về chỗ cũ');
  const D = '.dlg[aria-label="Chia màn hình"]', view = (q) => q.click(H + '.tabs button:text-is("Xem")'), rb = (q, l) => q.locator(H + '.ribbon button', { hasText: new RegExp('^' + l + '$') }).first().click();
  await p.click('.doc-tab.home'); const k2 = await two(() => p.click('.dt-tools button[title="Cửa sổ mới"]')); await k2.click('.launch-sheet'); await k2.waitForSelector(H + '.cells'); await k2.waitForTimeout(400);
  await p.click('.launch-sheet'); await p.waitForSelector(H + '.cells'); await p.waitForTimeout(400); const placed = (q) => q.evaluate(() => window.__log.filter((x) => x[0] === 'place').map((x) => x.slice(1).join()));
  await p.evaluate(() => { localStorage.setItem('poffice.splitDir', 'side'); }); await view(p); await rb(p, 'Xem song song'); const wd = p.locator(`${D} section[aria-label^="Cửa sổ "] .sbs-doc`).first(); await wd.waitFor();
  await p.locator(`${D} .sbs-kind`, { hasText: 'Chia dọc' }).click(); await wd.click(); await p.click(`${D} .btn.primary`); await p.waitForTimeout(700);
  expect.deepEqual([await placed(p), await placed(k2)], [['0,40,1360,1500'], ['1360,40,1360,1500']]);
  const SC = H + '.sheet-scroll', st = (q) => q.$eval(SC, (e) => e.scrollTop); await p.waitForTimeout(400); await p.$eval(SC, (e) => { e.scrollTop += 300; }); await p.waitForTimeout(400); expect.equal(await st(k2), 300);
  await k2.$eval(SC, (e) => { e.scrollTop -= 100; }); await k2.waitForTimeout(400); expect.equal(await st(p), 200);
  await rb(p, 'Đặt lại vị trí cửa sổ'); await p.waitForTimeout(700); expect.equal((await placed(p)).length, 2);
  await view(k2); await rb(k2, 'Xem song song'); await k2.waitForTimeout(300); for (const q of [p, k2]) expect.ok((await q.evaluate(() => window.__log)).includes('unplace'), 'về chỗ cũ');
  await rb(p, 'Xem song song'); await wd.waitFor(); await p.locator(`${D} .sbs-kind`, { hasText: 'Chia ngang' }).click(); await wd.click(); await p.click(`${D} .btn.primary`); await p.waitForTimeout(700);
  expect.deepEqual([(await placed(p)).pop(), (await placed(k2)).pop()], ['0,40,2720,750', '0,790,2720,750']); await k2.close(); await p.waitForTimeout(400);

  step('chọn Mỗi tệp một cửa sổ riêng: tệp mới mở thành cửa sổ');
  await p.click('.doc-add'); await p.click('.pop-menu .pm-item:has-text("Mỗi tệp một cửa sổ riêng")'); await p.click('.doc-add');
  const w3 = await two(() => p.click('.pop-menu .pm-item:has-text("Trình chiếu Slide")')); await w3.waitForSelector('.slide-stage'); await w3.close();

  step('rút DeX: ẩn lệnh cửa sổ, tệp lại mở thành thẻ, không kẹt ở kiểu mỗi tệp một cửa sổ');
  const n = await p.locator('.doc-tab:not(.home)').count();
  await p.evaluate(() => { localStorage.setItem('t-dex', '0'); window.dispatchEvent(new Event('po-desk')); }); await p.click('.doc-tab.home');
  expect.equal(await p.locator('.dt-tools button[title="Cửa sổ mới"]').count(), 0);
  await p.click('.launch-writer'); await p.waitForFunction((n) => document.querySelectorAll('.doc-tab:not(.home)').length === n + 1, n);
  expect.deepEqual(errs, []); await cx.close();
};
