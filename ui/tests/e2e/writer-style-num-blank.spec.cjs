/* Góp ý 12:26 19/12/2026 (kèm ảnh): Enter sau dòng gạch đầu dòng (Kiểu 1) tạo dòng rỗng, chọn Kiểu 3 (bộ Kiểu hoặc Chép định dạng)
   → số "4." bị thụt vào tới cột chữ, không thẳng với "3." phía trên; phải xóa đi chọn lại kiểu mới được.
   Nguyên nhân: dòng rỗng giữ số bằng --bti (thụt treo) chỉ đo lúc dòng mới rỗng; áp kiểu xóa thuộc tính style → mất --bti. */
const { join } = require('path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, fixtures }) => {
  await W.openDocx(page, baseURL, join(fixtures, 'style-num-list.docx'), /xin chào/);
  const H = '.doc-host:not([hidden])';
  const markX = (sel, i) => page.locator(sel).nth(i).evaluate((e) => {
    const r = document.createRange(); r.setStart(e, 0); r.setEnd(e, 0);
    const b = e.getBoundingClientRect(), cs = getComputedStyle(e, '::before');
    // vị trí số = mép trái hộp chữ + text-indent (dòng có chữ) hoặc + lề âm của số thả nổi (dòng rỗng)
    return Math.round(b.left + parseFloat(getComputedStyle(e).paddingLeft) + (e.hasAttribute('data-blank') ? parseFloat(cs.marginLeft) : parseFloat(getComputedStyle(e).textIndent)));
  });
  const K3 = `${H} .body-ed [data-ps="Kieu3"]`;
  const x3 = await markX(K3, 2);

  step('Enter ở cuối dòng gạch đầu dòng ngay trên "dddd" → dòng rỗng Kiểu 1; Chép định dạng từ đoạn 3. sang → số 4. thẳng với 3.');
  const dIdx = await page.$$eval(`${H} .body-ed > *`, (els) => els.findIndex((e) => e.textContent.startsWith('dddd')));
  await page.evaluate((i) => {
    const prev = document.querySelectorAll('.doc-host:not([hidden]) .body-ed > *')[i - 1];
    const r = document.createRange(); r.selectNodeContents(prev); r.collapse(false);
    getSelection().removeAllRanges(); getSelection().addRange(r); prev.closest('[contenteditable="true"]').focus();
  }, dIdx);
  await page.keyboard.press('Enter');
  await W.settle(page, 300);
  // Chép định dạng từ đoạn "3. ccc" rồi bấm vào dòng rỗng (cách người dùng làm)
  await page.evaluate((i) => { window.__t = document.querySelectorAll('.doc-host:not([hidden]) .body-ed > *')[i]; }, dIdx);
  await page.locator(`${H} .body-ed p:has-text("cccccccccc")`).first().click();
  await page.click('button:has-text("Chép định dạng")');
  const bb = await page.evaluate(() => { const b = window.__t.getBoundingClientRect(); return { x: b.left + 200, y: b.top + b.height / 2 }; });
  await page.mouse.click(bb.x, bb.y);
  await W.settle(page, 500);
  const blank = `${H} .body-ed [data-ps="Kieu3"][data-blank]`;
  expect.equal(await page.locator(blank).count(), 2, 'dòng rỗng mới thành Kiểu 3 (cùng dòng rỗng cuối tệp)');
  expect.equal(await page.locator(blank).first().evaluate((e) => e.dataset.sn), '4.');
  const xb = await markX(blank, 0);
  expect.ok(Math.abs(xb - x3) <= 1, `số 4. thẳng với 3. (${xb} so với ${x3})`);

  step('Gõ chữ vào dòng đó: vẫn thẳng hàng');
  await page.evaluate(() => { const r = document.createRange(); r.setStart(window.__t, 0); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); });
  await page.keyboard.type('moi');
  await W.settle(page, 300);
  expect.ok(Math.abs(await markX(K3, 3) - x3) <= 1, 'dòng có chữ thẳng hàng');
};
