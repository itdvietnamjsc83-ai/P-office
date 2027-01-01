/* 29/12/2026 17:07 (W164): đường kẻ của lệnh Hình dạng › Đường thẳng in ra bị mờ. Hai nguyên nhân: đường mới vẽ màu xanh nhạt 0,5 pt (bảng chọn vẽ nét đen);
   in đen trắng thì hình vẽ đi qua bộ lọc thang xám nên trình in dựng thành ảnh. Nay nét đen 0,75 pt, in ra là nét véc-tơ đen. */
const { join } = require('node:path'); const { writeFileSync } = require('node:fs'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, browser, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1500, height: 950 }); await page.goto(baseURL + '#writer'); await page.waitForSelector('.ed'); await page.waitForTimeout(500);
  step('Chèn Đường thẳng, Mũi tên: nét đen như hình mẫu trong bảng chọn');
  for (const n of ['Đường thẳng', 'Mũi tên']) {
    await page.click('.tabs button:text-is("Chèn")'); await page.locator('.ribbon button:has(.rb-label:text-is("Hình khối")):visible').first().click();
    await page.locator(`.pop-menu .pm-item[title="${n}"]`).first().click(); await page.keyboard.press('Enter'); await page.waitForTimeout(300);
  }
  const ln = await page.$$eval('.ed .shape.wsh', (x) => x.map((e) => { const p = e.querySelector('g > path[stroke]:not(.wsh-hit)'); return [p.getAttribute('stroke'), p.getAttribute('stroke-width'), JSON.parse(e.dataset.ws).ln.w].join(); }));
  expect.deepEqual(ln, ['#000000,1,1', '#000000,1,1']);
  // một đường màu xanh (tệp cũ, tệp Word) để thử in đen trắng
  await page.evaluate(() => { const p = document.querySelectorAll('.ed .shape.wsh')[0].querySelector('g > path[stroke]:not(.wsh-hit)'); p.setAttribute('stroke', '#4472C4'); });
  const print = async (mono) => {
    await page.keyboard.press('Control+p'); await page.waitForSelector('.print-page .big-print');
    if (mono) { await page.click('.print-opts .vsel[aria-label="Màu in"]'); await page.click('.pop-menu .pm-item:has-text("In đen trắng")'); }
    await page.evaluate(() => { window.__poPrint = undefined; }); await page.click('.print-page .big-print'); await page.waitForFunction(() => !!window.__poPrint);
    const html = await page.evaluate(() => window.__poPrint.html); await page.keyboard.press('Escape'); await page.waitForTimeout(300);
    const pg = await browser.newPage(); await pg.setContent(html, { waitUntil: 'load' }); await pg.waitForTimeout(300);
    const st = await pg.$$eval('.po-page .shape.wsh', (x) => x.slice(0, 2).map((e) => { const s = e.querySelector('svg'), p = s.querySelector('g > path[stroke]:not(.wsh-hit)'); return getComputedStyle(s).filter + ' ' + getComputedStyle(p).stroke; }));
    const r = [st]; if (pg.pdf && browser.browserType().name() === 'chromium') { const f = join(out, `line-${mono ? 'mono' : 'mau'}.pdf`); writeFileSync(f, await pg.pdf({ preferCSSPageSize: true, printBackground: true })); r.push(execFileSync('pdfimages', ['-list', f]).toString().trim().split('\n').length - 2); }
    await pg.close(); return r;
  };
  step('In theo cài đặt máy in: nét véc-tơ, trang không có ảnh dựng thay');
  const a = await print(false); expect.deepEqual(a[0], ['none rgb(68, 114, 196)', 'none rgb(0, 0, 0)']); if (a.length > 1) expect.equal(a[1], 0, 'số ảnh trong trang PDF');
  step('In đen trắng: không qua bộ lọc, đường màu in đen hẳn');
  const b = await print(true); expect.deepEqual(b[0], ['none rgb(0, 0, 0)', 'none rgb(0, 0, 0)']); if (b.length > 1) expect.equal(b[1], 0, 'số ảnh trong trang PDF');
};
