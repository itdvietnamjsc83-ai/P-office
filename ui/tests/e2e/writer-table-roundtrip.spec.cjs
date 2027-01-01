/* 23/12/2026: chèn/sửa bảng trong tệp có sẵn → lưu → mở lại phải giữ nguyên cỡ chữ, độ rộng cột, chiều cao, màu.
   Lỗi cũ: ô bảng mới là chữ trần cỡ 12 (mở lại thành đoạn của Normal), cột chia theo chữ trên màn hình nhưng ghi đều nhau, màu của
   Kiểu bảng không vào tệp, đặt độ rộng bảng không đổi lưới cột, hàng không cho ngắt cao hơn trang chạy xuyên khe giữa hai trang. */
const { join } = require('node:path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = W.makeAdminDoc(out, 'trt.docx', 6);
  await W.openDocx(page, baseURL, f);
  const H = '.doc-host:not([hidden])', D = '.dlg[aria-label="Thuộc tính bảng"]';
  const tab = (t) => page.click(`${H} nav.tabs button.tab:text-is("${t}")`);
  const cell = (r, c) => page.locator(`${H} .body-ed table:has-text("Cột nội dung") > tbody > tr:not(.pg-gap)`).nth(r).locator(':scope > td').nth(c).locator('p').first();
  const info = () => page.evaluate(() => {
    const h = document.querySelector('.doc-host:not([hidden])'); const t = [...h.querySelectorAll('.body-ed table')].find((x) => x.textContent.includes('Cột nội dung'));
    const S = [...h.querySelectorAll('.body-sec .sheet')].map((s) => s.getBoundingClientRect()), M = JSON.parse(h.querySelector('.body-flow').dataset.margins);
    let bad = 0;
    for (const p of t.querySelectorAll('p')) { const g = document.createRange(); g.selectNodeContents(p); for (const r of g.getClientRects()) { if (r.width < 2 || r.height > 60) continue; const k = S.findIndex((s) => r.top >= s.top && r.top < s.bottom); if (k < 0 || r.top < S[k].top + M.t[k] - 4 || r.bottom > S[k].bottom - M.b[k] + 5) bad++; } }
    const R = [...t.rows].filter((r) => !r.classList.contains('pg-gap')), P = (c) => getComputedStyle(c.querySelector('p span') ?? c.querySelector('p'));
    return { bad, pages: S.length, w: Math.round(t.offsetWidth), cw: [...R[1].cells].map((c) => Math.round(c.offsetWidth)), h: R.map((r) => Math.round(r.offsetHeight)), fs: P(R[1].cells[1]).fontSize, head: getComputedStyle(R[0].cells[0]).backgroundColor + ' ' + P(R[0].cells[0]).color + ' ' + P(R[0].cells[0]).fontWeight };
  });

  step('Chèn bảng 3 × 3, gõ chữ, Kiểu bảng "Tiêu đề xanh": cỡ chữ của Normal, ba cột đều nhau');
  await W.caretAt(page, /^Nhiệm vụ 2:/, 'end');
  const fs = await page.evaluate(() => getComputedStyle([...document.querySelectorAll('.doc-host:not([hidden]) .body-ed p')].find((p) => /^Nhiệm vụ 2:/.test(p.textContent))).fontSize);
  await page.keyboard.press('Enter');
  await tab('Chèn');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Bảng")) .rb-caret`);
  await page.click('.pop-menu button:has-text("Bảng 3 cột × 3 hàng")');
  await W.settle(page);
  for (const t of ['STT', 'Cột nội dung', 'Ghi chú', '1', 'Nội dung rất dài để kiểm tra độ rộng cột không đổi theo lượng chữ trong ô của bảng']) { await page.keyboard.type(t); await page.keyboard.press('Tab'); }
  await tab('Thiết kế bảng');
  await page.click(`${H} .ribbon button:has-text("Tiêu đề xanh")`);
  await W.settle(page);
  let a = await info();
  expect.equal(a.fs, fs, 'cỡ chữ trong ô');
  expect.ok(Math.max(...a.cw) - Math.min(...a.cw) <= 2, 'cột đều: ' + a.cw);
  expect.equal(a.head, 'rgb(60, 129, 181) rgb(255, 255, 255) 700');

  step('Thuộc tính bảng: rộng 9 cm → cả ba cột co lại theo');
  await cell(1, 0).click({ button: 'right' });
  await page.click('.pop-menu button:has-text("Thuộc tính bảng…")');
  await page.fill(`${D} input[aria-label="Độ rộng bảng"]`, '9');
  await page.click(`${D} .dlg-foot button:text-is("OK")`);
  await W.settle(page);
  a = await info();
  expect.ok(Math.abs(a.w - (9 * 96) / 2.54) <= 3, 'rộng 9 cm: ' + a.w);

  step('Hàng không cho ngắt mà cao hơn một trang: vẫn chia theo dòng, không chữ nào nằm ở khe giữa hai trang');
  await cell(1, 1).click();
  await page.evaluate(() => document.execCommand('insertHTML', false, Array.from({ length: 22 }, (_, i) => `<p>Đoạn ${i + 1}. Nội dung dài trong một ô để hàng cao hơn cả một trang giấy.</p>`).join('')));
  await W.settle(page);
  await cell(1, 0).click();
  await tab('Bố cục bảng');
  await page.click(`${H} .ribbon button:has-text("Cho phép hàng ngắt qua trang")`);
  await W.settle(page);
  a = await info();
  expect.equal(a.bad, 0, 'dòng nằm ngoài vùng chữ của trang');

  step('Lưu DOCX, mở lại: số trang, độ rộng cột, chiều cao hàng, cỡ chữ, màu giữ nguyên');
  const saved = await W.saveDocx(page, join(out, 'trt-saved.docx'));
  await W.openDocx(page, baseURL, saved);
  const b = await info();
  expect.deepEqual({ ...b, h: 0 }, { ...a, h: 0 });
  b.h.forEach((h, i) => expect.ok(Math.abs(h - a.h[i]) <= 1, `hàng ${i + 1}: ${a.h[i]} → ${h}`));
};
