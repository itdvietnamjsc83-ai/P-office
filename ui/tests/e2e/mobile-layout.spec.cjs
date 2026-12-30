/* Bản di động (kế hoạch 3.19, Mục 7.10): điện thoại dạng thanh, màn ngoài / màn trong máy gập (Galaxy Z Fold 6/7/8, iPhone Duo).
   Chạy trong trình duyệt với ?ff=phone (coi như máy cảm ứng, bố cục theo bề rộng):
   - điện thoại 412×915: thanh lệnh dưới đáy thay Ribbon, trang vừa màn hình, bảng lệnh trượt lên rồi tự thu lại;
   - mở máy gập (884×1000) → bố cục màn trong (hàng lệnh lớn, Thêm, thu phóng nổi, A−/A+), chữ đang soạn còn nguyên (không tải lại); gập lại → về điện thoại;
   - chạm giữ → menu ngữ cảnh; Sheet nhập công thức; Slide dải hình thu nhỏ, ngăn hiệu ứng đóng sẵn;
   - máy tính (không ?ff) giữ nguyên giao diện cũ. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const ctx = await browser.newContext({ viewport: { width: 412, height: 915 }, hasTouch: true, isMobile: true });
  const page = await ctx.newPage();
  const errors = [];
  page.on('pageerror', (e) => errors.push(e.message));
  const url = baseURL + '?ff=phone';
  // chạm giữ 1,7 giây: Chromium qua CDP; WebKit phát contextmenu (việc installLongPress làm trên iPhone/iPad)
  const isChromium = browser.browserType().name() === 'chromium';
  const longPress = async (x, y) => {
    if (isChromium) {
      const cdp = await ctx.newCDPSession(page);
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x, y }] });
      await page.waitForTimeout(1700);
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
      await cdp.detach();
      return;
    }
    // WebKit máy tính không tạo được Touch giả: phát thẳng contextmenu như installLongPress làm trên iPhone/iPad
    await page.evaluate(([x, y]) => {
      document.elementFromPoint(x, y).dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: x, clientY: y, button: 2 }));
    }, [x, y]);
  };

  step('Center trên điện thoại: html[data-ff=phone], ô ứng dụng xếp 2 cột');
  await page.goto(url);
  await page.waitForSelector('.launch-writer');
  expect.equal(await page.evaluate(() => document.documentElement.dataset.ff), 'phone');
  const cols = await page.locator('.launch-row').evaluate((e) => getComputedStyle(e).gridTemplateColumns.split(' ').length);
  expect.equal(cols, 2, 'Center: 2 cột');

  step('Writer trên điện thoại: không có Ribbon, có thanh lệnh dưới đáy, trang A4 vừa bề rộng');
  await page.click('.launch-writer');
  await page.waitForSelector('.m-bar');
  expect.equal(await page.locator('nav.tabs').count(), 0, 'không có hàng tab Ribbon');
  expect.ok(await page.locator('.doc-tabs').isVisible(), 'thanh tài liệu đang mở hiện (đóng, chuyển tài liệu)');
  const pw = await page.locator('.body-sec').first().evaluate((e) => e.getBoundingClientRect().width);
  expect.ok(pw <= 412 && pw > 300, 'trang vừa màn hình: ' + pw);
  expect.equal(await page.locator('.pane.left').count(), 0, 'ngăn Dẫn hướng đóng sẵn');

  step('Gõ chữ, mở bảng lệnh Trang đầu, chạm Đậm → bảng tự thu lại, chữ đậm');
  await page.locator('.body-ed p').first().click();
  await page.keyboard.type('Soạn trên điện thoại');
  await page.keyboard.down('Shift'); for (let i = 0; i < 9; i++) await page.keyboard.press('ArrowLeft'); await page.keyboard.up('Shift');
  await page.locator('.m-tab', { hasText: 'Trang đầu' }).click();
  await page.waitForSelector('.m-sheet');
  const btnH = await page.locator('.m-sheet .rb-btn').first().evaluate((e) => e.getBoundingClientRect().height);
  expect.ok(btnH >= 38, 'nút trong bảng lệnh đủ lớn để chạm: ' + btnH);
  await page.locator('.m-sheet button[title^="Đậm"]').first().click();
  await page.waitForTimeout(100);
  expect.equal(await page.locator('.m-sheet').count(), 0, 'bảng lệnh tự thu lại');
  const bold = await page.evaluate(() => [...document.querySelectorAll('.body-ed b, .body-ed strong, .body-ed span')].some((e) => /thoại/.test(e.textContent) && (e.tagName === 'B' || e.tagName === 'STRONG' || +getComputedStyle(e).fontWeight >= 600)));
  expect.ok(bold, 'chữ đã đậm');

  step('Mở máy gập (màn trong 884×1000) → bố cục màn trong (một hàng thẻ + một hàng lệnh lớn), chữ còn nguyên');
  await page.evaluate(() => { window.__noReload = 1; });
  await page.setViewportSize({ width: 884, height: 1000 });
  await page.waitForSelector('nav.tabs');
  expect.equal(await page.evaluate(() => document.documentElement.dataset.ff), 'tablet');
  expect.equal(await page.locator('.m-bar').count(), 0, 'không còn thanh lệnh dưới đáy');
  expect.ok(await page.locator('.t-row').isVisible(), 'hàng lệnh lớn hiện');
  expect.equal(await page.locator('.ribbon').count(), 0, 'không bê Ribbon máy tính vào màn trong');

  expect.equal(await page.evaluate(() => window.__noReload), 1, 'không tải lại trang');
  expect.ok((await page.locator('.body-ed').innerText()).includes('Soạn trên điện thoại'), 'chữ đang soạn còn nguyên');

  step('Màn trong: nút lệnh ≥ 44 điểm; Thêm mở bảng đủ lệnh, chạm lệnh xong tự thu lại');
  const rowH = await page.locator('.t-row .rb-btn').first().evaluate((e) => e.getBoundingClientRect().height);
  expect.ok(rowH >= 44, 'nút hàng lệnh đủ lớn: ' + rowH);
  await page.locator('.t-more-btn').click();
  await page.waitForSelector('.m-sheet.t-more');
  expect.ok(await page.locator('.m-sheet.t-more .rb-group', { hasText: 'Bộ nhớ tạm' }).count() > 0, 'bảng Thêm có đủ nhóm');
  await page.locator('.m-sheet.t-more button[title^="Nghiêng"]').first().click();
  await page.waitForTimeout(100);
  expect.equal(await page.locator('.m-sheet.t-more').count(), 0, 'bảng Thêm tự thu lại');

  step('Không còn thanh màu phía trên; Lưu (thêm 29/12: màn trong không có nút Lưu nào), Hoàn tác, Làm lại, Tìm ở cuối hàng thẻ tệp (duyệt 26/12)');
  expect.equal(await page.locator('.titlebar').count(), 0, 'bỏ thanh tiêu đề');
  expect.equal(await page.locator('.dt-touch button').evaluateAll((b) => b.map((x) => x.getAttribute('aria-label')).join()), 'Lưu,Hoàn tác,Làm lại,Tìm');
  expect.ok(await page.locator('.doc-tabs').evaluate((e) => e.getBoundingClientRect().height) <= 36, 'chỉ một hàng thẻ tệp phía trên');
  const it0 = await page.locator('.body-ed').first().innerHTML();
  await page.locator('.dt-touch button[aria-label="Hoàn tác"]').click(); await page.waitForTimeout(200);
  expect.ok((await page.locator('.body-ed').first().innerHTML()) !== it0, 'Hoàn tác có tác dụng');
  await page.locator('.dt-touch button[aria-label="Làm lại"]').click(); await page.waitForTimeout(200);

  step('Mở nhiều tệp: thẻ đang mở luôn hiện trọn, không bị nhóm nút che');
  const pm = await (await browser.newContext({ viewport: { width: 412, height: 915 }, hasTouch: true, isMobile: true })).newPage();
  await pm.goto(baseURL + '?ff=phone#writer'); await pm.waitForSelector('.body-ed p');
  for (let k = 0; k < 3; k++) { await pm.locator('.doc-add').click(); await pm.locator('[role=menu] >> text="Tài liệu Writer"').click(); await pm.waitForTimeout(600); }
  const cov = await pm.evaluate(() => [document.querySelector('.doc-tab.on').getBoundingClientRect().right, document.querySelector('.dt-touch').getBoundingClientRect().left]);
  expect.ok(cov[0] <= cov[1] + 1, 'thẻ đang mở bị che: ' + cov.join());
  await pm.context().close();

  step('Nút cỡ trang ở thanh dưới: chạm mới mở bảng, chỉ phóng nội dung, chạm ra ngoài thì đóng');
  const chrome = () => page.evaluate(() => ['.t-tabs', '.t-bar', '.statusbar'].map((q) => document.querySelector(q).getBoundingClientRect().height).join());
  const h0 = await chrome();
  const pw0 = await page.locator('.body-sec').first().evaluate((e) => e.getBoundingClientRect().width);
  expect.equal(await page.locator('.sz-pop').count(), 0, 'lúc đầu không có bảng nào che trang');
  await page.locator('.sz-btn[aria-label="Cỡ tài liệu"]').click();
  await page.locator('.sz-pop button[aria-label="Thu nhỏ tài liệu"]').click();
  await page.waitForTimeout(150);
  const pw1 = await page.locator('.body-sec').first().evaluate((e) => e.getBoundingClientRect().width);
  expect.ok(pw1 < pw0 - 20, 'trang nhỏ lại: ' + pw0 + ' → ' + pw1);
  expect.equal(await chrome(), h0, 'giao diện giữ nguyên');
  const pop = await page.locator('.sz-pop').boundingBox(), sb0 = await page.locator('.statusbar').boundingBox();
  expect.ok(pop.y > 0 && pop.y + pop.height <= sb0.y + 1 && pop.x + pop.width <= sb0.x + sb0.width, 'bảng nằm trên thanh dưới, trong màn hình');
  await page.mouse.click(300, 400); await page.waitForTimeout(100);
  expect.equal(await page.locator('.sz-pop').count(), 0, 'chạm ra ngoài thì đóng');

  step('A+ / A− chỉ đổi cỡ giao diện, không đổi thu phóng tài liệu');
  const z0 = await page.locator('.z-pct').innerText();
  const tbH = await page.locator('.t-tabs').evaluate((e) => e.getBoundingClientRect().height);
  await page.locator('.sz-btn[aria-label="Cỡ giao diện"]').click();
  await page.locator('button[aria-label="Phóng to giao diện"]').click();
  await page.waitForTimeout(150);
  const tbH2 = await page.locator('.t-tabs').evaluate((e) => e.getBoundingClientRect().height);
  expect.ok(tbH2 > tbH + 2, 'hàng thẻ lệnh lớn hơn: ' + tbH + ' → ' + tbH2);
  expect.equal(await page.locator('.z-pct').innerText(), z0, 'thu phóng tài liệu không đổi');
  const pw2b = await page.locator('.body-sec').first().evaluate((e) => e.getBoundingClientRect().width);
  expect.ok(Math.abs(pw2b - pw1) < 2, 'trang không đổi cỡ khi đổi cỡ giao diện');
  await page.locator('button[aria-label="Thu nhỏ giao diện"]').click();
  expect.equal(await page.evaluate(() => localStorage.getItem('poffice.uiScale')), '100');

  step('Gập lại (màn ngoài 412×915) → về bố cục điện thoại, thu phóng lại vừa màn hình');
  await page.setViewportSize({ width: 412, height: 915 });
  await page.waitForSelector('.m-bar');
  expect.ok((await page.locator('.body-ed').innerText()).includes('Soạn trên điện thoại'));
  const pw2 = await page.locator('.body-sec').first().evaluate((e) => e.getBoundingClientRect().width);
  expect.ok(pw2 <= 412, 'trang vừa màn ngoài: ' + pw2);

  step('Chạm giữ trên trang → menu ngữ cảnh như chuột phải');
  const box = await page.locator('.body-ed p').first().boundingBox();
  await page.evaluate(() => getSelection().collapseToEnd()); // bỏ vùng chọn cũ (tay cầm của nó nằm ngay đầu đoạn)
  await longPress(Math.round(box.x + box.width / 2), Math.round(box.y + box.height / 2));
  await page.waitForSelector('.pop-menu', { timeout: 3000 });
  await page.keyboard.press('Escape');

  step('Sheet trên điện thoại: nhập công thức =2+3 → 5');
  await page.goto('about:blank'); await page.goto(url + '#sheet');
  await page.waitForSelector('.cells td');
  expect.ok(await page.locator('.m-bar').isVisible(), 'Sheet có thanh lệnh dưới đáy');
  await page.locator('td[data-a="A1"]:visible').last().click();
  await page.keyboard.type('=2+3'); await page.keyboard.press('Enter');
  expect.equal((await page.locator('td[data-a="A1"]:visible').last().innerText()).trim(), '5');

  step('Slide trên điện thoại: dải hình thu nhỏ, ngăn hiệu ứng đóng, trang chiếu vừa màn hình');
  await page.goto('about:blank'); await page.goto(url + '#slide');
  await page.waitForSelector('.thumbs .thumb');
  expect.equal(await page.locator('.pane.right').count(), 0, 'ngăn hiệu ứng đóng sẵn');
  const tb = await page.locator('.thumbs').boundingBox();
  expect.ok(tb.width > 380 && tb.height < 140, 'dải hình thu nhỏ nằm ngang');

  step('Màn trong Sheet: ô lớn hơn cho ngón tay (125%), Slide dải hình thu nhỏ dọc');
  await page.setViewportSize({ width: 884, height: 1104 });
  await page.goto('about:blank'); await page.goto(baseURL + '?ff=tablet#sheet');
  await page.waitForSelector('.t-row');
  expect.equal(await page.locator('.z-pct').innerText(), '125%', 'Sheet 125%');
  await page.locator('.sz-btn[aria-label="Cỡ trang tính"]').click(); await page.locator('.sz-pop button:text-is("Vừa màn hình")').click(); await page.waitForTimeout(200);
  expect.ok(await page.evaluate(() => { const f = document.querySelector('td[data-a="F2"]').getBoundingClientRect(); return f.right <= innerWidth + 2 && f.right > innerWidth * 0.9; }), 'Vừa màn hình: cột cuối có dữ liệu nằm sát mép phải');
  await page.goto('about:blank'); await page.goto(baseURL + '?ff=tablet#slide');
  await page.waitForSelector('.thumbs .thumb');
  const tv = await page.locator('.thumbs').boundingBox();
  expect.ok(tv.height > tv.width, 'dải hình thu nhỏ dọc');

  step('Màn trong Writer: ngăn Dẫn hướng đóng sẵn; thanh tài liệu đang mở có nút đóng hiện sẵn, chạm được');
  await page.goto('about:blank'); await page.goto(baseURL + '?ff=tablet#writer');
  await page.waitForSelector('.t-row');
  expect.equal(await page.locator('.pane.left').count(), 0, 'Dẫn hướng đóng');
  const dx = page.locator('.doc-tab.on .dt-x');
  expect.equal(await dx.evaluate((e) => getComputedStyle(e).opacity), '1', 'nút đóng hiện sẵn');
  const dxb = await dx.boundingBox();
  expect.ok(dxb.width >= 36 && dxb.y >= 0, 'nút đóng đủ lớn: ' + JSON.stringify(dxb));
  await page.locator('.doc-tab.home').tap();
  await page.waitForSelector('.launch-writer');
  await page.locator('.doc-tab:not(.home)').first().tap();
  await page.waitForSelector('.t-row');
  await dx.tap();
  await page.waitForTimeout(300);
  if (await page.locator('.dlg').count()) await page.locator('.dlg button', { hasText: /Không lưu/ }).first().click();
  await page.waitForTimeout(200);
  expect.equal(await page.locator('.doc-tab:not(.home)').count(), 0, 'đã đóng tài liệu');

  step('Chạm đúp vào chữ = chỉ bôi đen từ (không mở menu); chạm giữ trên vùng bôi đen = menu lệnh, giữ nguyên vùng chọn');
  await page.goto('about:blank'); await page.goto(baseURL + '?ff=tablet#writer');
  await page.waitForSelector('.t-row');
  expect.equal(await page.evaluate(() => getComputedStyle(document.documentElement).touchAction), 'pan-x pan-y', 'khóa chụm phóng cả giao diện');
  await page.locator('.body-ed p').first().click();
  await page.keyboard.press('Control+End'); await page.keyboard.press('Enter'); await page.keyboard.type('Một hai ba bốn');
  const wb = await page.evaluate(() => { const w = document.createTreeWalker(document.querySelector('.body-ed'), NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode()) && !t.data.includes('Một hai')); const r = document.createRange(); const o = t.data.indexOf('Một hai'); r.setStart(t, o + 4); r.setEnd(t, o + 7); const q = r.getBoundingClientRect(); return { x: q.left + q.width / 2, y: q.top + q.height / 2 }; });
  await page.touchscreen.tap(wb.x, wb.y);
  await page.waitForTimeout(60);
  await page.touchscreen.tap(wb.x, wb.y);
  await page.waitForTimeout(250);
  expect.equal(await page.evaluate(() => window.getSelection().toString()), 'hai', 'chạm đúp chọn đúng một từ');
  expect.equal(await page.locator('.pop-menu').count(), 0, 'chạm đúp không mở menu');
  step('Hai tay cầm đầu/cuối vùng chọn hiện ra; kéo tay cầm cuối sang phải → chọn rộng thêm');
  await page.waitForTimeout(100);
  expect.ok(await page.locator('.sel-h-s i').isVisible() && await page.locator('.sel-h-e i').isVisible(), 'có tay cầm đầu và cuối');
  const he = await page.locator('.sel-h-e i').boundingBox();
  const endPt = await page.evaluate(() => { const w = document.createTreeWalker(document.querySelector('.body-ed'), NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode()) && !t.data.includes('Một hai')); const o = t.data.indexOf('Một hai'); const r = document.createRange(); r.setStart(t, o + 12); r.setEnd(t, o + 14); const q = r.getBoundingClientRect(); return { x: q.right, y: q.bottom }; });
  await page.mouse.move(he.x + 11, he.y + 11); await page.mouse.down();
  await page.mouse.move(endPt.x, endPt.y + 14, { steps: 6 }); await page.mouse.up();
  await page.waitForTimeout(100);
  expect.equal(await page.evaluate(() => window.getSelection().toString()), 'hai ba bốn', 'kéo tay cầm mở rộng vùng chọn');
  // đặt lại vùng chọn 'hai' cho bước chạm giữ
  await page.touchscreen.tap(wb.x, wb.y); await page.waitForTimeout(60); await page.touchscreen.tap(wb.x, wb.y); await page.waitForTimeout(250);
  await longPress(Math.round(wb.x), Math.round(wb.y));
  await page.waitForSelector('.pop-menu');
  expect.equal(await page.evaluate(() => window.getSelection().toString()), 'hai', 'chạm giữ giữ nguyên vùng bôi đen');
  await page.keyboard.press('Escape');
  if (isChromium) {
    step('Chạm giữ vào từ khác (ngoài vùng bôi đen) → chọn từ tại chỗ chạm rồi mới mở menu');
    const w1 = await page.evaluate(() => { const w = document.createTreeWalker(document.querySelector('.body-ed'), NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode()) && !t.data.includes('Một hai')); const o = t.data.indexOf('Một hai'); const r = document.createRange(); r.setStart(t, o + 11); r.setEnd(t, o + 13); const q = r.getBoundingClientRect(); return { x: q.left + q.width / 2, y: q.top + q.height / 2 }; });
    await longPress(Math.round(w1.x), Math.round(w1.y));
    await page.waitForSelector('.pop-menu');
    expect.equal(await page.evaluate(() => window.getSelection().toString()), 'bốn', 'menu tác động đúng từ vừa chạm giữ: ' + await page.evaluate(() => JSON.stringify(window.getSelection().toString())));
    await page.keyboard.press('Escape');
  }

  step('Gập nửa máy (Flex Mode): nửa dưới là bảng đủ lệnh luôn mở');
  await page.goto('about:blank'); await page.goto(baseURL + '?ff=tablet&posture=half#writer');
  await page.waitForSelector('.t-dock .m-sheet.docked');
  const dk = await page.locator('.t-dock').boundingBox();
  expect.ok(dk.height > 400 && dk.y > 450, 'bảng lệnh ở nửa dưới: ' + JSON.stringify(dk));
  await page.locator('.t-dock button[title^="Đậm"]').first().click();
  expect.equal(await page.locator('.t-dock .m-sheet').count(), 1, 'bảng lệnh vẫn mở sau khi chạm lệnh');
  await ctx.close();
  expect.deepEqual(errors, [], 'không lỗi trên trang');

  step('Cùng một tệp: bản di động (màn trong, điện thoại) hiện giống hệt bản máy tính – cùng số trang, cùng ngắt dòng, cùng chỗ chia trang');
  const layoutOf = async (vp, q) => {
    const c = await browser.newContext({ viewport: vp, hasTouch: !!q });
    const pg = await c.newPage();
    await pg.goto(baseURL + (q ?? '') + '#writer');
    await pg.waitForSelector('.body-ed p');
    await pg.waitForTimeout(1200);
    const r = await pg.evaluate(() => ({
      total: document.querySelector('.statusbar')?.textContent.match(/tổng (\d+)/)?.[1],
      paras: [...document.querySelectorAll('.body-ed > p, .body-ed > h1, .body-ed > h2, .body-ed > h3, .body-ed td p')].map((e) => e.offsetHeight),
      // trang chứa từng đoạn (theo khung .sheet của từng trang) = chỗ chia trang
      gaps: (() => { const sh = [...document.querySelectorAll('.sheet')].map((e) => e.getBoundingClientRect()); return [...document.querySelectorAll('.body-ed > p, .body-ed > h1, .body-ed > h2, .body-ed > h3')].map((e) => { const r = e.getBoundingClientRect(); return sh.findIndex((q) => r.top + 1 >= q.top && r.top < q.bottom && r.left + 1 >= q.left && r.left < q.right); }); })(),
    }));
    await c.close();
    return r;
  };
  const dsk = await layoutOf({ width: 1366, height: 900 });
  expect.ok(dsk.total && dsk.paras.length > 10 && new Set(dsk.gaps).size > 1, 'tệp mẫu nhiều trang: ' + dsk.total + ' trang, ' + dsk.paras.length + ' đoạn');
  for (const [vp, q] of [[{ width: 884, height: 1104 }, '?ff=tablet'], [{ width: 412, height: 915 }, '?ff=phone']]) {
    const m = await layoutOf(vp, q);
    expect.equal(m.total, dsk.total, q + ': cùng số trang');
    expect.deepEqual(m.paras, dsk.paras, q + ': cùng chiều cao từng đoạn (cùng ngắt dòng)');
    expect.deepEqual(m.gaps, dsk.gaps, q + ': cùng chỗ chia trang');
  }

  step('Samsung DeX / màn hình ngoài: bản Android dùng giao diện như bản Windows/Mac; rút màn hình ngoài → về màn trong cảm ứng, tài liệu giữ nguyên');
  const dex = await browser.newContext({ viewport: { width: 1600, height: 900 }, hasTouch: true });
  await dex.addInitScript(() => { window.__poMobile = true; window.__desk = true; window.PoAndroid = { isDesktopMode: () => window.__desk, takeIntentUri: () => null, print: () => {} }; });
  const p3 = await dex.newPage();
  await p3.goto(baseURL + '#writer');
  await p3.waitForSelector('nav.tabs');
  expect.equal(await p3.evaluate(() => document.documentElement.dataset.ff), 'desktop');
  expect.ok(await p3.locator('.ribbon').isVisible(), 'Ribbon đầy đủ như bản máy tính');
  expect.equal(await p3.locator('.t-row, .m-bar, .sz, .dt-touch button').count(), 0, 'không có thanh lệnh cảm ứng');
  expect.ok(await p3.locator('.statusbar input[type=range]').isVisible(), 'thanh thu phóng như bản máy tính');
  await p3.locator('.body-ed p').first().click();
  await p3.keyboard.type('DeX ');
  await p3.evaluate(() => { window.__desk = false; window.dispatchEvent(new Event('po-desk')); });
  await p3.setViewportSize({ width: 884, height: 1104 });
  await p3.waitForSelector('.t-row');
  expect.ok((await p3.locator('.body-ed').innerText()).includes('DeX'), 'chữ vừa gõ còn nguyên');
  await dex.close();

  step('Máy tính (không ?ff): giữ nguyên Ribbon, không có thanh lệnh di động');
  const d = await browser.newContext({ viewport: { width: 1366, height: 820 } });
  const p2 = await d.newPage();
  await p2.goto(baseURL + '#writer');
  await p2.waitForSelector('nav.tabs');
  expect.equal(await p2.locator('.m-bar').count(), 0);
  expect.equal(await p2.evaluate(() => document.documentElement.dataset.ff), 'desktop');
  await d.close();
};
