/* 30/12/2026 – tắt Tiêu đề hàng cột (Xem › Hiển thị, hoặc tệp Excel lưu sẵn trạng thái này): bề rộng mọi cột bị lệch đi một cột, biểu đồ và ảnh lệch 40×24 px,
   cột cố định thứ hai dồn về mép trái. Bật hay tắt tiêu đề thì ô, đối tượng, ngăn cố định phải giữ nguyên vị trí so với ô A1. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden]) ', tab = (n) => page.locator(H + 'nav.tabs button.tab').filter({ hasText: new RegExp('^\\s*' + n + '\\s*$') }).first().click();
  const geo = () => page.evaluate(() => {
    const g = [...document.querySelectorAll('.doc-host:not([hidden]) .sheet-scroll .grid')].pop(), at = (a) => g.querySelector(`td[data-a="${a}"]`)?.getBoundingClientRect(), o = at('A1'), r = (v) => Math.round(v);
    return { cells: ['A5', 'B5', 'C5', 'D5', 'E5', 'F5', 'C9'].map((a) => { const q = at(a); return q ? [r(q.left - o.left), r(q.top - o.top), r(q.width), r(q.height)].join('/') : '-'; }).join(' '), obj: [...g.querySelectorAll('.sh-chart, .sh-pic')].map((e) => { const q = e.getBoundingClientRect(); return [r(q.left - o.left), r(q.top - o.top), r(q.width)].join('/'); }).join(' ') };
  });
  await page.setViewportSize({ width: 1400, height: 820 });
  for (const [f, obj] of [['x02_dinh_dang', 0], ['x06_bieu_do', 1], ['x07_anh_ghi_chu_lien_ket', 1]]) {
    step(f + ': tắt rồi bật tiêu đề hàng cột');
    await page.goto(baseURL); await page.waitForSelector('button.launch.open'); const [fc] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await fc.setFiles(join(__dirname, '../fixtures/compat', f + '.xlsx')); await page.waitForSelector(H + 'td[data-a="C9"]'); await page.waitForTimeout(600);
    const a = await geo(); if (obj) expect.ok(a.obj, f + ' phải có biểu đồ hoặc ảnh');
    await tab('Xem'); const b = page.locator(H + '.rb-btn', { hasText: /^\s*Tiêu đề hàng cột\s*$/ }).first(); await b.click(); await page.waitForSelector(H + '.grid.nohead'); await page.waitForTimeout(200);
    expect.deepEqual(await geo(), a, f + ': tắt tiêu đề'); await b.click(); await page.waitForTimeout(200); expect.deepEqual(await geo(), a, f + ': bật lại');
  }
  step('Cố định hai cột khi tắt tiêu đề: cuộn ngang thì hai cột cố định vẫn nằm cạnh nhau');
  await page.goto('about:blank'); await page.goto(baseURL + '#sheet'); await page.waitForSelector(H + 'td[data-a="C3"]'); await page.locator(H + 'td[data-a="C3"]').click(); await tab('Xem');
  await page.locator(H + '.rb-btn', { hasText: 'Cố định ngăn' }).first().click(); await page.locator('.pop-menu button, .pop-menu [role="menuitem"]').filter({ hasText: /^\s*Cố định ngăn/ }).first().click();
  await page.locator(H + '.rb-btn', { hasText: /^\s*Tiêu đề hàng cột\s*$/ }).first().click(); await page.waitForTimeout(200);
  const two = () => page.evaluate(() => { const q = (a) => document.querySelector(`.doc-host:not([hidden]) .grid td[data-a="${a}"]`).getBoundingClientRect(), a = q('A3'), b = q('B3'); return [Math.round(a.left), Math.round(b.left - a.right)]; });
  const t0 = await two(); await page.locator(H + '.sheet-scroll').evaluate((e) => { e.scrollLeft = 400; }); await page.waitForTimeout(250); expect.deepEqual(await two(), t0);
};
