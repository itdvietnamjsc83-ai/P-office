/* Dự thảo 3.22 (góp ý 19/12/2026): thẻ ngữ cảnh Danh sách dùng chung máy tính và di động.
   - Con trỏ vào danh sách → hiện thẻ Danh sách (máy tính không tự chuyển thẻ; màn cảm ứng tự mở, ra khỏi danh sách về thẻ cũ).
   - Kiểu dấu/số bày sẵn, Lên cấp/Xuống cấp, Bắt đầu từ − n +, Vị trí dấu / Chữ cách dấu − / + bước 0,25 cm, Bỏ danh sách.
   - Tay nắm ⋮⋮ trước dấu: kéo sang phải một nấc (1,27 cm) = xuống một cấp, kéo về = lên cấp. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const run = async (ff) => {
    const ctx = await browser.newContext(ff ? { viewport: { width: 884, height: 1000 }, hasTouch: true } : { viewport: { width: 1366, height: 900 } });
    const page = await ctx.newPage();
    const errors = [];
    page.on('pageerror', (e) => errors.push(e.message));
    await page.goto(baseURL + (ff ? '?ff=' + ff : '') + '#writer');
    await page.waitForSelector('.body-ed');
    await page.waitForTimeout(500);
    const H = '.doc-host:not([hidden])';
    const press = async (sel) => { const l = page.locator(sel).first();  if (ff) await l.tap(); else await l.click(); await page.waitForTimeout(80); };
    const tabSel = ff ? '.t-tabs .tab' : '.tabs .tab';
    const info = () => page.evaluate(() => {
      const n = getSelection().anchorNode; const el = n && (n.nodeType === 3 ? n.parentElement : n); const li = el && el.closest('li');
      if (!li) return null;
      let lv = 0; for (let p = li.parentElement; p && p.closest('.body-ed'); p = p.parentElement.closest('ul,ol')) lv++;
      return { tag: li.parentElement.tagName, lv, bu: li.parentElement.dataset.bu || '', nf: li.parentElement.dataset.nf || '', ml: li.style.marginLeft, nh: li.style.getPropertyValue('--nh'), start: li.parentElement.style.getPropertyValue('--start') };
    });

    step((ff || 'máy tính') + ': gõ ba dòng, bật dấu đầu dòng → có thẻ Danh sách');
    await page.click(`${H} .body-ed p`);
    await page.keyboard.press('Control+End'); await page.keyboard.press('Enter');
    await page.keyboard.type('Mot'); await page.keyboard.press('Enter'); await page.keyboard.type('Hai'); await page.keyboard.press('Enter'); await page.keyboard.type('Ba');
    await page.keyboard.press('Shift+ArrowUp'); await page.keyboard.press('Shift+ArrowUp');
    await page.keyboard.press('Control+Shift+L');
    await page.waitForTimeout(200);
    const ctxTab = page.locator(tabSel, { hasText: 'Danh sách' });
    expect.equal(await ctxTab.count(), 1, 'có thẻ Danh sách');
    const onTab = async () => (await page.locator(tabSel + '.on').first().innerText()).trim();
    if (ff) expect.equal(await onTab(), 'Danh sách', 'màn cảm ứng tự mở thẻ Danh sách');
    else { expect.equal(await onTab(), 'Trang đầu', 'máy tính không tự chuyển thẻ'); await ctxTab.click(); }
    await page.keyboard.press('ArrowRight'); // về một điểm (mục Ba)
    await page.evaluate(() => { const li = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed li')].find((l) => l.textContent === 'Hai'); const r = document.createRange(); r.setStart(li.firstChild, 1); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); document.dispatchEvent(new Event('selectionchange')); });
    await page.waitForTimeout(150);
    expect.equal((await info()).tag, 'UL');

    const cut = await page.evaluate(() => [...document.querySelectorAll('.ribbon .rb-label, .t-row .rb-label')].filter((l) => l.offsetParent && l.scrollWidth > l.clientWidth + 1).map((l) => l.textContent));
    expect.equal(cut.length, 0, 'tên lệnh không bị cắt: ' + cut);
    step('Kiểu dấu ✓, rồi đổi sang đánh số a.');
    await press('button[aria-label="Dấu đầu dòng ✓"]');
    expect.equal((await info()).bu, '✓', 'đổi dấu thành ✓');
    await press('button[aria-label^="Đánh số a. "]');
    let i = await info();
    expect.equal(i.tag, 'OL'); expect.equal(i.nf, 'n6', 'đánh số a.');

    step('Xuống cấp / Lên cấp');
    await press('button[title*="xuống một cấp"]');
    expect.equal((await info()).lv, 2, 'xuống cấp 2');
    await press('button[title*="lên một cấp"]');
    expect.equal((await info()).lv, 1, 'về cấp 1');

    step('Bắt đầu từ + → số đầu danh sách thành 2');
    await press('button[aria-label="Bắt đầu từ: tăng"]');
    expect.equal((await info()).start, '1', '--start = 1 (bắt đầu từ 2)');
    await press('button[aria-label="Bắt đầu từ: giảm"]');
    expect.equal((await info()).start, '0');

    step('Vị trí dấu + và Chữ cách dấu + (bước 0,25 cm) cho cả danh sách');
    const v0 = await page.locator('.rb-step', { hasText: 'Vị trí dấu' }).locator('.rb-step-v').innerText();
    await press('button[aria-label="Vị trí dấu: tăng"]');
    const v1 = await page.locator('.rb-step', { hasText: 'Vị trí dấu' }).locator('.rb-step-v').innerText();
    const cm = (t) => parseFloat(t.replace(',', '.'));
    expect.ok(Math.abs(cm(v1) - cm(v0) - 0.25) < 0.02, 'vị trí dấu tăng 0,25 cm: ' + v0 + ' → ' + v1);
    const g0 = await page.locator('.rb-step', { hasText: 'Chữ cách dấu' }).locator('.rb-step-v').innerText();
    await press('button[aria-label="Chữ cách dấu: tăng"]');
    const g1 = await page.locator('.rb-step', { hasText: 'Chữ cách dấu' }).locator('.rb-step-v').innerText();
    expect.ok(Math.abs(cm(g1) - cm(g0) - 0.25) < 0.02, 'chữ cách dấu tăng 0,25 cm: ' + g0 + ' → ' + g1);
    const mls = await page.evaluate(() => [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed ol > li')].map((l) => l.style.marginLeft));
    expect.ok(mls.length === 3 && mls.every((m) => m === mls[0] && m), 'cả ba mục cùng vị trí: ' + mls);
    await page.keyboard.press('Control+z'); await page.keyboard.press('Control+z');
    await page.waitForTimeout(150);

    step('Kéo tay nắm ⋮⋮ sang phải một nấc → xuống cấp; kéo về → lên cấp');
    await page.evaluate(() => { const li = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed li')].find((l) => l.textContent === 'Hai'); const r = document.createRange(); r.setStart(li.firstChild, 1); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); document.dispatchEvent(new Event('selectionchange')); });
    await page.waitForTimeout(150);
    const gb = await page.locator('.li-grip').boundingBox();
    expect.ok(gb && gb.width > 10, 'có tay nắm');
    const cx = gb.x + gb.width / 2, cy = gb.y + gb.height / 2;
    await page.mouse.move(cx, cy); await page.mouse.down();
    await page.mouse.move(cx + 30, cy, { steps: 4 });
    await page.mouse.move(cx + 56, cy, { steps: 4 });
    expect.equal((await page.locator('.li-grip-tip').innerText()).trim(), 'Cấp 2', 'nhãn báo cấp');
    expect.equal((await info()).lv, 2, 'kéo phải một nấc = cấp 2');
    await page.mouse.move(cx + 2, cy, { steps: 4 });
    await page.mouse.up();
    expect.equal((await info()).lv, 1, 'kéo về = cấp 1');
    expect.ok(!(await page.locator('.li-grip-tip').isVisible()), 'thả tay thì ẩn nhãn');

    step('Bỏ danh sách → đoạn thường, thẻ Danh sách mất' + (ff ? ', về thẻ cũ' : ''));
    await press('button[title^="Đưa các mục đang chọn về đoạn"]');
    await page.waitForTimeout(200);
    expect.equal(await info(), null, 'không còn mục danh sách');
    expect.equal(await ctxTab.count(), 0, 'thẻ Danh sách mất');
    if (ff) expect.equal(await onTab(), 'Trang đầu', 'về thẻ Trang đầu');
    expect.equal(errors.length, 0, 'không lỗi trang: ' + errors.join(' | '));
    await ctx.close();
  };
  await run(null);
  // màn cảm ứng (?ff=tablet) chỉ có ở nhánh di động
  const touch = await (async () => { const pg = await browser.newPage(); await pg.goto(baseURL + '?ff=tablet#writer'); await pg.waitForSelector('.body-ed'); const ok = await pg.evaluate(() => !!document.querySelector('.t-tabs')); await pg.close(); return ok; })();
  if (!touch) return;
  await run('tablet');

  step('Điện thoại: thẻ Danh sách thành một hàng lệnh trên thanh thẻ; Thêm mở bảng đủ lệnh, tên lệnh không bị cắt');
  const ctx = await browser.newContext({ viewport: { width: 412, height: 915 }, hasTouch: true, isMobile: true });
  const page = await ctx.newPage();
  await page.goto(baseURL + '?ff=phone#writer');
  await page.waitForSelector('.body-ed'); await page.waitForTimeout(500);
  await page.locator('.doc-host:not([hidden]) .body-ed p').first().tap();
  await page.keyboard.press('Control+End'); await page.keyboard.press('Enter'); await page.keyboard.type('Mot');
  await page.keyboard.press('Control+Shift+L'); await page.waitForTimeout(300);
  expect.ok(await page.locator('.m-quick').isVisible(), 'có hàng lệnh Danh sách');
  await page.locator('.m-quick button[aria-label="Đánh số 1. 2."]').tap();
  expect.equal(await page.evaluate(() => getSelection().anchorNode.parentElement.closest('li').parentElement.tagName), 'OL', 'chạm 1. → đánh số');
  await page.locator('.m-quick .t-more-btn').tap(); await page.waitForTimeout(300);
  expect.ok(await page.locator('.m-sheet').isVisible(), 'mở bảng Danh sách');
  const cut = await page.evaluate(() => [...document.querySelectorAll('.m-sheet .rb-label')].filter((l) => l.offsetParent && l.scrollWidth > l.clientWidth + 1).map((l) => l.textContent));
  expect.equal(cut.length, 0, 'tên lệnh không bị cắt: ' + cut);
  await ctx.close();
};
