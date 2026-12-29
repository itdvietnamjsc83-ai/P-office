/* 29/12/2026 – giao diện tiếng Anh: chọn ở Tệp › Tùy chọn, có hiệu lực từ lần mở sau; mọi thẻ lệnh không còn chữ tiếng Việt;
   chữ của tài liệu (ô, đề mục, trang chiếu) giữ nguyên kể cả khi trùng một nhãn giao diện ("Trang", "Tổng"). */
const VI = '[ạảấầẩẫậắằẳẵặẹẻẽếềểễệỉĩịọỏốồổỗộớờởỡợụủũứừửữựỳỵỷỹđăơưàáâãèéêìíòóôõùúý]';
module.exports = async ({ page, baseURL, expect, step }) => {
  const b = page.context().browser(), H = '.doc-host:not([hidden]) ';
  const left = (p) => p.evaluate((re) => {
    const R = new RegExp(re, 'i'), out = [], SKIP = '.ed, .slide, .thumbs, td, .nav-list, .sheet-tabs, .fx-bar, style, script, svg, .hf-area, .fn-area';
    const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    for (let n; (n = w.nextNode());) { const e = n.parentElement; if (R.test(n.data) && e.getClientRects().length && !e.closest(SKIP)) out.push(n.data.trim()); }
    for (const e of document.querySelectorAll('button[title], input[placeholder]')) { const v = e.title || e.placeholder; if (R.test(v) && !e.closest('.nav-list')) out.push('@' + v); }
    return [...new Set(out)].filter((x) => !/Kế hoạch|Báo cáo|Bài trình|Bảng tính|Quý|Mở đầu|Kết quả|Định hướng|Chào hỏi|Hạng mục|Dự toán|Nguyễn An|Trần Bình|Lê Chi|Khung mẫu gồm|Đề nghị bổ sung/.test(x));
  }, VI);

  step('chọn English ở Tùy chọn, mở lại thì đổi');
  await page.goto('about:blank'); await page.goto(`${baseURL}?ff=desktop#writer`); await page.waitForSelector('nav.tabs button.tab');
  await page.locator(H + 'nav.tabs button.tab').first().click(); await page.locator('button:visible').filter({ hasText: /^\s*Tùy chọn\s*$/ }).first().click();
  await page.locator('button:visible').filter({ hasText: /^English$/ }).first().click();
  expect.equal(await page.evaluate(() => localStorage.getItem('poffice.lang')), 'en', 'nhớ lựa chọn');
  await page.evaluate(() => localStorage.removeItem('poffice.lang'));

  for (const [ff, w, h] of [['desktop', 1500, 900], ['desktop', 1100, 760]]) { // điện thoại, màn trong canh ở nhánh di động
    const cx = await b.newContext({ viewport: { width: w, height: h }, hasTouch: ff !== 'desktop' }), p = await cx.newPage(), errs = [];
    p.on('pageerror', (e) => errs.push(e.message)); await p.addInitScript((m) => { localStorage.setItem('poffice.lang', 'en'); if (m) window.__poMobile = true; }, ff !== 'desktop');
    for (const app of ['writer', 'sheet', 'slide']) {
      step(`${ff}, ${app}`);
      await p.goto(`${baseURL}?ff=${ff}&app=${app}#${app}`); const q = ff === 'phone' ? H + '.m-bar button' : H + 'nav.tabs button.tab'; await p.waitForSelector(q); await p.waitForTimeout(500);
      const bad = new Set(await left(p)), n = await p.locator(q).count(); let seen = 0;
      for (let i = 0; i < n; i++) {
        const x = p.locator(q).nth(i), t = (await x.textContent()).trim(); if (!t || /^(File|About|\d+%|Aa)$/.test(t)) continue;
        await x.click({ timeout: 1500 }).catch(() => {}); await p.waitForTimeout(80); seen++; for (const s of await left(p)) bad.add(t + ': ' + s);
        if (ff === 'phone') await p.keyboard.press('Escape');
      }
      expect.ok(seen >= 6, `${ff} ${app}: số thẻ đã xem ${seen}`);
      expect.equal([...bad].join('\n'), '', `${ff} ${app}: chữ tiếng Việt còn sót`);
    }
    expect.equal(errs.join('\n'), '', ff + ': lỗi trang');
    await cx.close();
  }

  step('chữ của ô trùng nhãn giao diện không bị dịch');
  const cx = await b.newContext({ viewport: { width: 1500, height: 900 } }), p = await cx.newPage(); await p.addInitScript(() => localStorage.setItem('poffice.lang', 'en'));
  await p.goto(`${baseURL}?ff=desktop#sheet`); await p.waitForSelector('td[data-a="K30"], td[data-a="H12"]');
  for (const s of ['Tổng', 'Trang', 'Trong']) { await p.locator('td[data-a="H12"]').click(); await p.keyboard.type(s); await p.keyboard.press('Enter'); expect.equal((await p.locator('td[data-a="H12"]').textContent()).trim(), s, 'chữ trong ô'); }
  await cx.close();
};
