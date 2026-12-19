/* Góp ý 10:48 18/12/2026: mục lục đã chọn 6 cấp → mở Tùy chỉnh mục lục phải có sẵn đủ 6 dòng định dạng (trước chỉ 3, phải bấm
   lại "Hiện đến cấp"); thụt cấp 4–6 tăng đều (không số lẻ 1.799); ô Xem trước có đủ các cấp. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL);
  await page.click('button.launch.launch-writer');
  await page.waitForSelector('.body-ed');
  await page.waitForTimeout(400);
  const H = '.doc-host:not([hidden])';
  await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    ed.innerHTML = '<p><br></p><h1>Một</h1><h2>Hai</h2><h3>Ba</h3><p data-outline="4">Bốn</p><p data-outline="5">Năm</p><p data-outline="6">Sáu</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
    const r = document.createRange(); r.setStart(ed.firstChild, 0); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); ed.focus();
  });
  await page.waitForTimeout(400);
  step('Tham chiếu › Mục lục ▾ › Mục lục tự động – đủ 6 cấp → Tùy chỉnh mục lục có sẵn 6 dòng định dạng');
  await page.click(`${H} nav.tabs button.tab:text-is("Tham chiếu")`);
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Mục lục")) .rb-caret`);
  await page.click('.pop-menu button:has-text("đủ 6 cấp")');
  await page.waitForTimeout(500);
  expect.equal(await page.$$eval(`${H} .toc .toc-row`, (r) => r.length), 6, 'mục lục 6 dòng');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Mục lục")) .rb-caret`);
  await page.click('.pop-menu button:has-text("Tùy chỉnh mục lục…")');
  const D = '.dlg[aria-label="Tùy chỉnh mục lục"]';
  await page.waitForSelector(D);
  const rows = await page.$$eval(`${D} table.toc-lv tbody tr`, (t) => t.map((r) => r.className + '|' + r.querySelectorAll('input[type=number]')[1].value));
  expect.equal(rows.length, 6, 'bảng định dạng: ' + rows.join(' '));
  expect.ok(rows.every((r) => r.startsWith('|')), 'cả 6 cấp đang bật: ' + rows.join(' '));
  expect.ok(rows.every((r) => /^\|-?\d+(\.\d{1,2})?$/.test(r)), 'thụt tròn số: ' + rows.join(' '));
  expect.ok(/Đề mục cấp 6/.test(await page.textContent(`${D} .toc-prev`)), 'xem trước có cấp 6');
};
