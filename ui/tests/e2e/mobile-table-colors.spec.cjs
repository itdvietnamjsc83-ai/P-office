/* 28/12/2026 (C11, W141, W144 trên di động) – hộp Màu sắc, Tách ô, Viền và tô nền dùng được bằng ngón tay trên điện thoại và màn trong: hộp nằm gọn
   trong màn hình, nút Đồng ý thấy được, không phải cuộn ngang; ma trận màu kéo bằng ngón; kết quả áp đúng vào ô đang chọn. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ', SHOT = process.env.MTC_SHOT;
  const cx = await page.context().browser().newContext({ hasTouch: true, isMobile: true, viewport: { width: 384, height: 832 } }); const p = await cx.newPage(); p.setDefaultTimeout(15000);
  await p.addInitScript(() => { window.__poMobile = true; });
  for (const [ff, w, h] of [['phone', 384, 832], ['tablet', 816, 906]]) {
    await p.setViewportSize({ width: w, height: h }); await p.goto('about:blank'); await p.goto(baseURL + '?ff=' + ff + '#writer'); await p.waitForSelector(H + '.body-ed');
    await p.evaluate((H) => { const ed = document.querySelector(H + '.body-ed'); ed.innerHTML = '<p>Đầu</p><table class="tbl" style="width:100%"><tbody>' + '<tr><td>A</td><td>B</td><td>C</td></tr>'.repeat(4) + '</tbody></table><p>Cuối</p>'; ed.dispatchEvent(new Event('input', { bubbles: true })); }, H);
    await p.waitForTimeout(800);
    const cell = (r, i) => p.locator(H + '.body-ed table tr').nth(r).locator('td').nth(i);
    /** chạy lệnh: thẻ trên thanh dưới (điện thoại) hoặc thanh thẻ (màn trong), rồi nút trong bảng lệnh */
    const cmd = async (tab, q) => {
      const t = ff === 'phone' ? p.locator(`${H}.m-bar button:has-text("${tab}")`).first() : p.locator(`nav.tabs button.tab:text-is("${tab}")`);
      await t.scrollIntoViewIfNeeded(); await t.tap(); await p.waitForTimeout(350);
      let b = p.locator(`${ff === 'phone' ? '.m-sheet ' : ''}${q}`).locator('visible=true').first();
      if (!(await b.count())) { await p.locator('.t-more-btn:visible').first().tap(); await p.waitForTimeout(300); b = p.locator('.m-sheet ' + q).first(); }
      await b.scrollIntoViewIfNeeded(); await b.tap(); await p.waitForTimeout(350);
    };
    const fits = async (title) => {
      const D = `.dlg[aria-label="${title}"]`; await p.waitForSelector(D); await p.waitForTimeout(200); if (SHOT) await p.screenshot({ path: `${SHOT}/${ff}-${title}.png` });
      const r = await p.evaluate((D) => { const d = document.querySelector(D), q = d.getBoundingClientRect(), b = d.querySelector('.btn.primary').getBoundingClientRect(); return { l: q.left, r: q.right, t: q.top, b: q.bottom, okB: b.bottom, okR: b.right, wide: [d, ...d.querySelectorAll('*')].filter((e) => e.scrollWidth > e.clientWidth + 2 && /auto|scroll/.test(getComputedStyle(e).overflowX) && !e.matches('[role=tablist], .seg')).map((e) => e.className + ' ' + e.scrollWidth + '>' + e.clientWidth) }; }, D);
      expect.ok(r.l >= -1 && r.r <= w + 1 && r.t >= -1 && r.b <= h + 1 && r.okB <= h && r.okR <= w, `${ff} ${title}: vừa màn hình ` + JSON.stringify(r)); expect.equal(r.wide.join(), '', `${ff} ${title}: không cuộn ngang`); return D;
    };
    step(`${ff}: Tách ô`);
    await cell(1, 1).tap(); await p.waitForTimeout(400); await cmd('Bố cục bảng', '.rb-btn:has(.rb-label:text-is("Tách ô"))');
    let D = await fits('Tách ô'); await p.fill(`${D} input[aria-label="Số cột"]`, '2'); await p.fill(`${D} input[aria-label="Số hàng"]`, '1'); await p.locator(`${D} .btn.primary`).tap(); await p.waitForSelector(D, { state: 'detached' });
    expect.equal(await p.locator(H + '.body-ed table tr').nth(1).locator('td').count(), 4, ff + ' ô chia đôi');
    step(`${ff}: Viền và tô nền, màu lấy từ hộp Màu sắc`);
    if (await p.locator('.m-sheet').count()) await p.keyboard.press('Escape'); await cell(3, 0).tap(); await p.waitForTimeout(400); await cmd('Thiết kế bảng', '.rb-btn:has(.rb-label:text-is("Viền và tô nền"))');
    D = await fits('Viền và tô nền');
    await p.locator(`${D} .bd-set:has-text("Lưới")`).tap(); await p.locator(`${D} .color-field`).first().tap(); await p.locator('button:has-text("Chọn thêm màu…"):visible').last().tap();
    const M = await fits('Màu sắc'); await p.locator(`${M} [role=tab]:has-text("Tùy chỉnh")`).tap(); await fits('Màu sắc');
    const m = await p.locator(`${M} .cd-mat`).boundingBox(), cdp = await cx.newCDPSession(p), T = (type, x, y) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: x === undefined ? [] : [{ x, y }] });
    await T('touchStart', m.x + 5, m.y + m.height / 2); for (let i = 1; i <= 6; i++) await T('touchMove', m.x + 5 + (i * m.width) / 12, m.y + m.height / 2 - i * 4); await T('touchEnd'); await p.waitForTimeout(700); // chạm lại ngay sau khi kéo thì Chrome coi là chạm đôi, không sinh click
   
    const col = await p.inputValue(`${M} input[aria-label="Mã màu"]`), hue = await p.locator(`${M} .cd-mat i`).evaluate((e) => parseFloat(e.style.left)); expect.ok(Math.abs(hue - (5 + m.width / 2)) < 8, `${ff} kéo ma trận màu tới giữa: ${hue} / ${m.width / 2}`);
    await p.locator(`${M} .btn.primary`).tap(); await p.waitForSelector(M, { state: 'detached' }); await p.locator(`${D} .bd-set:has-text("Lưới")`).tap(); await p.locator(`${D} .btn.primary`).tap(); await p.waitForSelector(D, { state: 'detached' }); await p.waitForTimeout(300);
    const got = await cell(0, 0).evaluate((c) => c.style.borderTopColor), rgb = `rgb(${[1, 3, 5].map((i) => parseInt(col.slice(i, i + 2), 16)).join(', ')})`; expect.equal(got, rgb, ff + ' màu viền');
  }
  await cx.close();
};
