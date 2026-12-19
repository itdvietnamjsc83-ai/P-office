/* Góp ý 11:47 18/12/2026: chữ dài trong ô không bật Xuống dòng phải hiện tràn sang các ô trống bên phải như Excel
   (trước: cắt và hiện "…"). Gặp ô có nội dung thì dừng; bật Xuống dòng hoặc số thì không tràn. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet:Tran_o.xlsx');
  await page.waitForSelector('.cells td');
  const G = '.doc-host:not([hidden]) .sheet-scroll:not(.pane)';
  const nb = page.locator('.namebox:visible').first();
  const go = async (a) => { await nb.fill(a); await nb.press('Enter'); };
  const T = '– Giá lựa chọn là giá đã gồm thuế GTGT theo báo giá; cột “Giá trước thuế” dùng để ghi vào cột Giá trị trước VAT';
  step('Gõ chữ dài vào A3 → tràn sang B3, C3… (ô trống), không có dấu …');
  await go('A3'); await page.keyboard.type(T); await page.keyboard.press('Enter');
  const info = () => page.evaluate((G) => { const td = document.querySelector(G + ' td[data-a="A3"]'); const sp = td.querySelector('.ov-span'); const tw = sp ? sp.scrollWidth : 0; return { ov: td.classList.contains('ov-cell'), w: sp ? sp.getBoundingClientRect().width : 0, tdw: td.getBoundingClientRect().width, tw, clipped: sp ? sp.scrollWidth > sp.clientWidth + 1 : true }; }, G);
  let i = await info();
  expect.ok(i.ov && i.w > i.tdw * 3, 'tràn sang ô bên: ' + JSON.stringify(i));
  expect.ok(!i.clipped, 'hiện đủ chữ khi các ô bên trống');
  step('Gõ vào E3 → chữ A3 dừng trước E3');
  await go('E3'); await page.keyboard.type('x'); await page.keyboard.press('Enter');
  const lim = await page.evaluate((G) => { const a = document.querySelector(G + ' td[data-a="A3"] .ov-span')?.getBoundingClientRect(); const e = document.querySelector(G + ' td[data-a="E3"]').getBoundingClientRect(); return a ? e.left - a.right : 'không tràn'; }, G);
  expect.ok(typeof lim === 'number' && Math.abs(lim) <= 2, 'dừng ở mép E3: ' + lim);
  step('Bật Xuống dòng cho A3 → không tràn nữa');
  await go('A3');
  await page.locator('.ribbon button:has(.rb-label:text-is("Xuống dòng")):visible').first().click();
  await page.waitForTimeout(300);
  expect.ok(!(await info()).ov, 'ô Xuống dòng không tràn');
};
