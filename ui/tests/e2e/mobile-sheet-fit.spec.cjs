/* 28/12/2026 – mọi thẻ lệnh của Writer, Sheet, Slide trên điện thoại và màn trong: nút trong bảng lệnh xuống dòng đủ, không nút nào chìa ra ngoài màn hình
   (vùng Kiểu tự giãn của máy tính từng làm "Đặt làm mặc định" mất một nửa). */
module.exports = async ({ page, baseURL, expect, step }) => {
  const b = page.context().browser(), H = '.doc-host:not([hidden]) ', bad = [];
  for (const [ff, w, h] of [['phone', 384, 832], ['phone', 360, 780], ['tablet', 712, 829], ['tablet', 816, 906]]) {
    const cx = await b.newContext({ viewport: { width: w, height: h }, hasTouch: true, isMobile: true }), p = await cx.newPage(); await p.addInitScript(() => { window.__poMobile = true; });
    for (const app of ['writer', 'sheet', 'slide']) {
      step(`${ff} ${w} px, ${app}`);
      await p.goto('about:blank'); await p.goto(`${baseURL}?ff=${ff}#${app}`); const q = ff === 'phone' ? H + '.m-bar button' : 'nav.tabs button.tab'; await p.waitForSelector(q); await p.waitForTimeout(600);
      const names = (await p.$$eval(q, (l) => l.map((e) => e.textContent.trim()))).filter((t) => t && !/^(Tệp|Thông tin.*|\d+%|Aa)$/.test(t)); let n = 0;
      for (const t of names) {
        const tab = p.locator(q).filter({ hasText: new RegExp('^\\s*' + t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*$') }).first(); await tab.scrollIntoViewIfNeeded(); await tab.tap(); await p.waitForTimeout(200);
        if (ff === 'tablet') { const m = p.locator('.t-more-btn:visible').first(); if (!(await m.count())) continue; await m.tap(); await p.waitForTimeout(200); }
        if (!(await p.locator('.m-sheet .ribbon').count())) continue; n++;
        const out = await p.evaluate(() => [...document.querySelectorAll('.m-sheet .ribbon :is(button, select, input)')].filter((e) => { const r = e.getBoundingClientRect(); return r.width > 0 && !e.closest('.rb-gallery') && (r.right > innerWidth + 1 || r.left < -1); }).map((e) => (e.title || e.textContent).slice(0, 30)));
        if (out.length) bad.push(`${ff} ${w} ${app} › ${t}: ${out.join(' | ')}`);
        await p.keyboard.press('Escape'); await p.waitForTimeout(150);
      }
      expect.ok(n >= 4, `${ff} ${app}: số thẻ đã xem ${n}`);
    }
    await cx.close();
  }
  expect.equal(bad.join('\n'), '', 'nút ngoài màn hình');
};
